# Office Tool

A local Flask app that generates Quotations, Tax Invoices (INV), and
Delivery Orders (DO) for **multiple lighting/electrical brands** run by the
same user: Artemis Lightings, Sololuce Lightings, ADS Lightings, Watt
Electricals. Two generation pipelines coexist: Tax Invoice/Delivery Order
(and legacy Quotations, code `QTN`) are Excel + PDF from a company template;
the current-standard Quotation (code `QTN2`) is a pixel-fidelity HTML design
rendered straight to PDF — see "Pixel-fidelity HTML document pipeline" below.

## Messages to Edy (rule, 2026-12-22)

Whenever you ask Edy to do something, offer something or ask their opinion,
write it in **bold** with a colour by theme. Chat has no text colours, so use
a coloured dot: 🟠 something to do, 🔵 an offer ("would you like..."),
🟣 an opinion or choice. Not for ordinary status text. Keep messages short
and easy to understand: everyday words, no technical terms. Edy must always see
when work is going on: keep the live progress checklist current from start to end.

## Skills for UI work

`.claude/skills/` holds a subset of Edy's shared skills (copied from
`MrWhiteER/claude-skills-sync`). Use them on any UI change in `app.py`:
`emil-design-eng` for interaction polish, `review-animations` /
`improve-animations` / `remove-animations` / `animation-performance` for
motion, `fix-layout-shift` for jumping content, `break-ui` for worst-case
data (long product names, empty fields) in forms and generated documents,
`humanizer` for user-facing text, `ponytail` for keeping changes small.
To refresh, copy the folders again from that repo.

Run with `python app.py` (or via the preview tool's `launch.json`, already
configured). Needs LibreOffice installed (used for all xlsx→PDF/PNG
conversions), Pillow (for openpyxl image handling), PyMuPDF (`fitz`, for
multi-page preview rendering — see below), and Playwright with Chromium
installed (`pip install playwright && playwright install chromium` — for the
QTN2 HTML/PDF pipeline, see below).

## File map

- **`app.py`** — the entire Flask backend *and* the frontend. The frontend is
  a single big HTML/CSS/JS string (`PAGE` variable) served at `/`. There is
  no separate template engine or JS bundler — edit the string directly.
- **`engine.py`** — document generation logic for the **xlsx pipeline**
  (QTN/INV/DO): filling templates via openpyxl, the folder scanner for "All
  Docs", product photo and datasheet catalog matching, brand/template
  resolution. `engine.HTML_DOC_TYPES` marks which doc types instead use...
- **`html_engine.py`** — the **HTML/PDF pipeline** (currently just `QTN2`,
  the standard "Quotation"): renders a Jinja2 template
  (`templates_html/<name>.html`) to HTML, then prints it to PDF via
  Playwright/headless Chromium. PDF-only — no `.xlsx` sibling. See
  "Pixel-fidelity HTML document pipeline" below for the full picture; this
  is a second, parallel generation pipeline living alongside the xlsx one,
  not a replacement.
- **`templates/<BRAND>/{QTN,INV,DO}.xlsx`** — one template set per brand.
  Falls back to `templates/ARTEMIS/*` if a brand has no template of its own.
  (Unrelated to `templates_html/` above, despite the similar name — this one
  is xlsx data files, not Jinja2 templates.)
- **`config.json`** — all persisted settings. Structure:
  ```
  {
    "brand": "ARTEMIS",            // currently active brand
    "units": [...],                 // unit dropdown options (PCS/MTR/...)
    "brand_settings": {
      "ARTEMIS": { "qtn_folder", "inv_folder", "do_folder",
                   "product_photos_folder", "datasheets_folder",
                   "templates_folder" },
      "SOLOLUCE": {...}, "ADS": {...}, "WATT": {...}
    }
  }
  ```
  Every brand has **independent** folders — Artemis's document folders are
  separate from Sololuce's, and each brand's product photo/datasheet catalog
  is its own.
- **`_cs_cache/`, `_cs_draft/`** — internal render caches (thumbnails, live
  preview drafts). Never written into the user's own document folders. Safe
  to delete; they'll be regenerated.
- **`static/logos/{artemis,sololuce,ads,watt}.png`** — real brand logos used
  in the brand switcher (top-left button, dropdown cards, Settings header) in
  place of the old plain colored sphere. Served automatically by Flask's
  default `static` folder — no route code needed. Sourced from
  `F:\1. Office\1. EDGAR FILES\1. GRAPHIC\<brand>\88. LOGO\` (Artemis's came
  from the logo already embedded in `templates/ARTEMIS/*.xlsx`; Sololuce's
  was cropped out of a logo-approval mockup sheet that had a mat/border baked
  in; Watt's is `WATT-ELECTRICALS-REMASTERED.png` cropped to drop the long
  decorative swoosh tail, already background-transparent so no keying
  needed). All four brands are now wired into `BRAND_LOGOS` in `app.py` — no
  brand still falls back to the plain colored `.bulb` sphere. ADS's tile uses
  `ADS-LOGO.png` (stacked "LIGHTING L.L.C" under the mark), not
  `ADS-LOGO-OFFICIAL.png` (side-by-side) used initially.
- **`static/logos/{artemis,sololuce}_watermark.png`** — background-keyed
  (transparent) versions used for the faint full-page watermark behind the
  main content (`#watermark` div, `BRAND_WATERMARKS` map in `app.py`). Made
  by thresholding out the flat background color from the tile logos (dark
  navy for Artemis, white for Sololuce) since those still have their
  background baked in — using the tile PNGs directly at low opacity would've
  shown a faint translucent box instead of just the wordmark. ADS's and
  Watt's watermarks reuse `ads.png`/`watt.png` directly since those are
  already background-transparent — no separate `_watermark.png` needed for
  either. All four brands now have a working watermark.

## Current real-world config (as of last session)

- **Artemis**: real QTN/INV/DO folders configured (three *separate* physical
  folders — "CLIENT QUOTATION 2023", "CLIENT INVOICES", "CLIENT DELIVERY
  NOTE"). Now also has product photo/datasheet catalog configured — points at
  the same Sololuce catalog folders on F:.
- **Sololuce**: product photo catalog (566 PNGs) and datasheet catalog (500+
  PDFs, some `.ai`) configured. No document folders yet.
- **ADS / Watt**: completely blank, not set up.

## Architecture notes worth knowing before changing things

- **Brand switcher** (top-left) changes `config.json`'s `"brand"` and
  everything else — active template, active document folders, active
  product catalog — follows from that.
- **Legacy files**: thousands of pre-existing documents don't follow the
  app's naming convention (`BRAND_TYPE_NUMBER_R#_COMPANY_PROJECT_DATE.ext`).
  `engine.scan_all()` still surfaces them via heuristic parsing
  (`_guess_type`, `_guess_date`, `read_items_from_doc`) so "All Docs" isn't
  empty. Untagged legacy docs show under every brand (deliberate decision).
- **"Open in CS"**: for app-generated files, opens the full edit form. For
  legacy files, does a best-effort import (pulls line items + any embedded
  photos via `read_items_from_doc`, leaves header fields blank) — it does
  **not** overwrite the original on save, since the layout isn't the same.
- **Photo/datasheet auto-matching**: typing a line-item description and
  blurring the field searches the current brand's catalog for a matching
  product name and shows a *suggestion* (not auto-applied) for photos, and
  direct links for datasheets. Matching is substring + word-boundary based
  on the catalog filenames (see `match_product_photo` / `match_datasheets`).
- **Preview rendering**: an embedded native PDF viewer (`<iframe>`) renders
  as a solid black box in this environment — dead end, don't reintroduce it.
  Hover preview and the "Open in CS" modal render a single page-1 PNG via
  LibreOffice (`engine.to_png`, cached in `_cs_cache`) and display it as
  `<img>` — deliberately page-1-only, the CS modal even says so in its title.
  The **live Build-view preview pane** (`#previewbox`) is different: it's
  multi-page. `/api/preview-draft` converts the draft xlsx to PDF
  (`engine.to_pdf`) then rasterizes *every* page via PyMuPDF
  (`engine.to_png_pages`, into `_cs_draft/draft_<n>.png`), and
  `/draft-preview?page=<n>` serves them individually. The frontend
  (`showPreviewPages`/`renderPreviewPages` in `app.py`'s JS) lays all pages
  out in a `#previewpages` flex container — stacked in "Single" mode, two
  per row with a small gap in "Double" mode (like Adobe's spread view).
  Double is the default whenever a draft has more than one page
  (`previewModeAuto`) but a user's explicit Single/Double click sticks until
  reload. Zoom (`previewZoom`, 40–300%) and the page width itself are
  recomputed on every render/resize (`computePageWidth`) so pages hug the
  pane's real width instead of leaving big empty margins. The `#previewimg`
  single-`<img>` element from before still exists alongside `#previewpages`
  and is used by the non-multi-page flows (`setPreviewImage`, called after
  Generate and when opening an app-generated file via "Open in CS") — only
  one of the two containers is visible at a time.
- **Resizable split**: the `.left`/`.right` columns in the Build view have a
  drag handle (`#resizer`) between them controlling a `--leftw` CSS variable
  on `<html>`, persisted to `localStorage` (`cs_leftw`) so it survives
  reloads. Disabled below the existing 980px responsive breakpoint (columns
  stack instead).
- **`#previewbox` must keep a bounded `height` (not `min-height`/`flex:1`)**.
  It was briefly changed to `flex:1;min-height:...` while fixing the oversized
  side-margins, which seemed harmless but silently broke internal scrolling —
  with no height cap the pane just grows to fit all pages and the whole
  *document* scrolls instead, which also makes the pan/hand-tool math
  (`box.scrollLeft`/`scrollTop`) a no-op since there's nothing to scroll
  internally. Fixed back to `height:calc(100vh - 150px)`. If the preview area
  ever needs resizing again, keep it a fixed/capped height, not a flexed one.
- **Preview pane viewer tools** (toolbar above `#previewbox`): hand/pan tool
  (`#pm-hand`, `togglePanTool`) drags via `scrollLeft`/`scrollTop`, holding
  **Space** pans temporarily without toggling the persistent tool (standard
  Photoshop/Acrobat/Figma convention — see `spacePanning` vs `panToolOn`), and
  **Ctrl+scroll** over the pane zooms instead of scrolling. These plus
  Single/Double, zoom −/+/Fit, and the resizer are meant to be the complete
  "PDF-viewer" toolkit for this pane — before adding another viewer control,
  check this list first.
- **`.pvpage` needs `flex-shrink:0;min-width:0`**. `#previewpages` is a flex
  container, and flex items default to an automatic `min-width` capped at
  their *intrinsic* content size — for an `<img>` that's its natural pixel
  resolution (the render DPI in `engine.to_png_pages`). Without
  `flex-shrink:0`, zoom silently stopped working above ~140% (the browser was
  quietly shrinking the explicit JS-computed width back down to the image's
  natural size, e.g. 1158px at the old 140dpi) even though `img.style.width`
  kept increasing correctly — `getComputedStyle` vs `element.style` disagreed,
  which is what gave it away. Render DPI is now 170 (`engine.to_png_pages`)
  so pages stay reasonably sharp further into the zoom range before
  upscaling blur becomes noticeable.
- **Datasheet pills must never navigate the page** (`.dspill` in the
  Line Items / Datasheets panel). They used to be `<a href=... target=_blank>`
  — if the browser ever routes that to the *same* tab instead of a new one
  (popup-blocker settings, embedded/preview contexts, etc.), it fully
  unloads this single-page app and wipes every unsaved field, since all
  state is in-memory JS with no persistence. Fixed by making them `<button>`s
  that call `openDatasheetCS(rel, name)`, which opens the datasheet as a
  page-1 PNG inside the existing `csmodal` (same pattern as `openCS()` for
  documents, via a new `/datasheet-thumb` route mirroring `/cs-thumb`) —
  never a real navigation. Don't reintroduce a plain link/`target=_blank`
  here even though it'd look simpler.
- **Autocomplete datalists (`#clients`/`#projects`/`#attns`/`#addresses`)
  are populated by `loadClients()`**, called at page init, after `generate()`,
  and on brand switch — not just when visiting All Docs. This used to be a
  real bug: the company-history datalist was only ever filled inside
  `loadIndex()` (the All Docs loader), so on a fresh Build session — now the
  default landing view — the "companies quoted before" dropdown was always
  empty until you happened to click into All Docs first. `attns`/`addresses`
  come from `QTN2` sidecar files (`engine.read_sidecar`) since those fields
  aren't part of the filename convention; `clients`/`projects` come from
  filenames the same way All Docs already did. If a new free-text field
  wants the same prediction treatment, extend `/api/index`'s aggregation and
  add a matching `<datalist>` + `list=` attribute — don't hand-roll a
  separate fetch.
- **`window.prompt()` / `alert()` / `confirm()` are unreliable in this
  preview environment** — they silently no-op instead of showing a dialog.
  Any "ask the user for a value" UI must be a real inline element (a text
  input that appears in place, a small popover menu), not a native dialog.
  The custom-unit input and the file-op context menu are the reference
  patterns for this.
- **Optional Discount & VAT (QTN + INV only — DO has no price column)**: a
  "Discount & VAT" card in the Build view (`#discvat-card`, hidden for DO)
  sends `discount:{enabled,mode,value}` / `vat:{enabled,mode,value}` (mode is
  `'percent'|'fixed'`, discount also has `'target'` — type a trailing `%` to
  mean percent, otherwise it's a flat amount; Target Price mode means "make
  the final price this number" and the discount needed is back-solved,
  `=MAX(subtotal-target,0)`, never a negative discount). VAT is computed on
  **Price After Discount**, not the raw subtotal, matching the requested row
  order. The summary block (`engine._write_summary_block`) grows/shrinks
  between 2 and 5 rows (`Subtotal` always, `Discount`+`Price After Discount`
  if discount is on, `Vat` if VAT is on, `Total` always) by inserting/deleting
  rows right after Subtotal (`engine._expand_rows` / the new
  `engine._remove_rows`) and rewriting every row's label+formula fresh each
  time — it never tries to patch the template's original 3 rows in place.
  The per-line "Vat 5%" item-table column and its header label follow the
  same master VAT checkbox (blank when off or when VAT is a fixed amount,
  since a lump sum can't be split per line). Defaults (`engine._norm_vat`
  when the key is absent) reproduce the old always-on 5% VAT so any caller
  that doesn't send these fields still gets identical output to before this
  feature existed. **Known gap**: reopening a saved file via "Open in CS"
  does not restore its discount/VAT settings (`read_full_record` was not
  extended) — it resets to the defaults, same as starting a new document.

## Client database (Clients tab)

A per-brand address book — `clients/<BRAND>.json` (array of records: `id`,
`name`, `category`, `attn`, `address`, `phone`, `landline`, `email`,
`website`, `trn`, `notes`, `logo`, `updated`), managed via
`load_clients`/`save_clients` in `app.py` and `GET /api/clients` /
`POST /api/clients` (create-or-update, keyed on `id`) /
`POST /api/clients-delete`. Follows the same per-brand-isolation pattern as
folders/catalogs/templates everywhere else in this app — switching brands
shows a completely different client list.

- **`category` = "Section"** in the editor UI: a free-text field (with a
  datalist of previously-used values so existing sections are easy to
  reuse) rather than a fixed enum — trading businesses' client taxonomies
  (Contractor / Consultant / Government / Individual / Distributor, or
  whatever this brand actually uses) aren't known in advance, so this lets
  the user define sections as they go instead of the app guessing wrong
  ones up front. The Clients grid (`renderClientsGrid`) groups cards under
  a `.clientsectionhead` per distinct category (blank → "Uncategorized",
  always sorted last), each collapsible via `toggleClientSection` —
  collapsed state lives only in the in-memory `COLLAPSED_SECTIONS` set, not
  persisted, since it's a viewing convenience rather than real data.
- **`landline`/`website`/`trn` were added alongside `phone`/`email`** as the
  other fields a real client record in this line of business typically
  needs — `phone` doubles as mobile, `landline` for office numbers, `trn`
  for the Trade License/Tax Registration Number invoices reference (same
  concept as this app's own `COMPANY_INFO.trn` in `html_engine.py`).

- **Logo storage**: stored as a base64 data URL directly inside the JSON
  record (same approach this app already uses for line-item photos), not as
  a separate file + serving route. Simpler, and fine at the expected scale
  (tens–low hundreds of clients); revisit if that ever becomes thousands.
- **Two entry points, one shared editor** (`#clientmodal`,
  `openClientEditor(id)`/`saveClientEditor()`): the full "Clients" tab
  (`#v-clients`, `loadClientsView`/`renderClientsGrid` — a card grid with
  search, "+ New Client", and per-card "Use in Build"/"Delete") and a
  compact quick-picker popover at the top of Build's "Client / Company" card
  (`#clientpicker`, `openClientPicker`/`applyClientPick`/`saveCurrentAsClient`)
  both funnel into the same modal for creating/editing.
- **The quick-picker is type-aware**: `applyClientPick`/`saveCurrentAsClient`
  only touch Attn/Address when `TYPE==='QTN2'` (those fields don't exist for
  QTN/INV/DO) — Company name is the only field filled for the other types,
  via `setCompanyVal`/`companyVal` (see the rich-text section below for why
  Company needs those two accessor functions instead of a plain `.value`).
  `saveCurrentAsClient` also checks for a same-name existing client and
  updates it in place rather than creating a duplicate.
- **Delete uses the double-click-to-confirm pattern** (`deleteClient(id,btn)`
  → arms on first click, `actuallyDeleteClient` on the second within ~2.5s),
  not `window.confirm()` — same reasoning as everywhere else in this app
  that needs a yes/no from the user (see the `window.prompt()`/`alert()`/
  `confirm()` note further down): it silently no-ops in the preview/testing
  environment. Reused in both the grid cards and the editor modal's Delete
  button.
- **"Import from documents" button** (`#clientsimportbtn` → `importClients()`
  → `POST /api/clients-import`, `api_clients_import` in `app.py`): bulk-
  populate from the brand's existing document history, for onboarding a
  brand that already has years of real files but an empty Clients tab.
  Reuses `engine.scan_all()` over `all_doc_folders()` (the same call
  `/api/index` makes) to collect every distinct `company_label` — for
  matched/convention filenames that's the company token baked into the name;
  for everything else it's the top-level subfolder name, since that's how
  the real pre-app archives are organized (folder-per-client, mostly).
  Existing clients (matched by name, case-insensitive) are left alone for
  the *name* — only missing companies get added — but the contact fields
  (attn/address/phone/landline/email/website/trn) get backfilled on BOTH
  new and pre-existing records, one field at a time, never overwriting one
  that's already non-blank. Safe to re-run at any time.
  **Folder-name noise**: real archive folders aren't all client names —
  year bins, "CASH", per-document-type buckets like "ABU DHABI QTN" show up
  too. `engine.looks_like_non_client_label()` filters the obvious cases
  (pure numbers, a small non-client denylist, and anything matching the
  existing `_TYPE_KEYWORDS` doc-type regexes) before import, but it's a
  heuristic, not exhaustive — expect some near-duplicate variants too (e.g.
  "ALTA DERMA" vs. "ALTA DERMA CLINIC", same real client filed under two
  folder names over the years). The user reviews and prunes/merges via the
  normal grid Delete button after each import; nothing here tries to
  auto-merge, since guessing wrong would silently conflate two different
  companies.
- **Contact-field backfill has two sources, tried in priority order per
  company** (both only fill fields that are still blank):
  1. QTN2 sidecars (`engine.read_sidecar`) for `attn`/`address` — exact,
     structured, but only exist for documents made with the new Quotation
     pipeline (`QTN2`), which is brand new, so real archives barely have any
     yet.
  2. `engine.extract_legacy_contact(xlsx_path)` — the actual workhorse, since
     nearly all real history is legacy QTN/INV/DO. **Key discovery**: these
     hand-built xlsx files never put the customer's company/attn/phone/
     address/email into real cell values at all (`fill_quotation`/
     `fill_invoice`/`fill_delivery_order` never write a customer-info cell,
     confirmed by inspecting several real files directly) — instead the
     "letterhead" block (company's own info + a "From"/"To" pair + the
     customer's block) was typed into free-floating DrawingML text-box
     *shapes*, which `openpyxl`'s normal `ws.cell(...)` reading can't see at
     all (it silently drops shape/drawing content — even prints a
     "DrawingML support is incomplete" warning). `extract_legacy_contact`
     reads `xl/drawings/drawing*.xml` straight out of the xlsx zip instead,
     regexes out each shape's `<a:t>` text runs, discards the shape that's
     our own letterhead (matched by brand-name token — checks all 4 brands,
     since one brand's folder tree can contain another brand's documents,
     e.g. `CLIENT INVOICES/2024/ADS INVOICES/...` living under Artemis's
     configured folder) and any shape that's just a bare "From"/"To"/"Buyer"/
     "TAX INVOICE"-style label, then classifies the one remaining shape's
     text fragments field-by-field via keyword/regex (email has an `@`,
     website has `www.`, TRN has the literal word, address matches PO
     Box/Emirate names, phone/landline/fax need the label word anchored to
     the *start* of the fragment). Returns `{}` — never guesses — whenever
     more or fewer than exactly one un-claimed shape remains, or nothing
     classified.
  - `api_clients_import` tries a company's most recent 5 xlsx files (via
    `xlsx_by_company`, sorted by `scan_all`'s date) and merges results
    field-by-field (first successful file wins each field), stopping early
    once every field is filled — bounds the work since some companies have
    hundreds of historical documents.
  - **Hard-won gotcha**: phone/landline/fax matching MUST anchor the label
    word to the start of the fragment, not `.search()` it anywhere in the
    string — a free substring search for "cell" (meant to catch "Cell:")
    matches inside the ordinary word "Excellence", which silently corrupted
    a real client's phone field with the text "ITALIAN EXCELLENCE" before
    this was caught by spot-checking a few of the 55 first-run results
    against the source files. Anchoring the regex to `^` fixed it and is
    covered by the "existing_names"-style re-run test in this file's
    history if this ever needs re-verifying.
  - Also expect the very occasional wrong pickup where a company's own real
    file just doesn't have the customer's info in a discoverable shape
    (e.g. a supplier's own catalog letterhead ends up being the only
    un-claimed shape) — this produces a real but *wrong* value, not a
    crash. Same review-after-import expectation as the name-only import
    above; nothing here is meant to be 100% precision on 100% of a
    multi-year hand-built archive.
- **`CLIENT_FIELDS`/`load_clients()` normalization** (`app.py`): older client
  records (saved before `category`/`landline`/`website`/`trn` existed) don't
  have those keys — `load_clients()` fills in `""` for any missing field on
  every read so callers never need scattered `.get(f, '')` everywhere.
- **Build's Company/Attn/Address prediction is unified with the Clients
  database**, not just document history. Two independent name sources
  existed before this: `CLIENTS`/`ATTNS`/`ADDRESSES` (from `/api/index` —
  every company/attn/address ever typed into a *generated document*) and
  `CLIENT_RECORDS` (from `/api/clients` — the curated Clients-tab address
  book). A brand-new client added only via the Clients tab wouldn't show up
  while typing in Build, and picking a document-history suggestion never
  filled Attn/Address, because the two lists were never cross-referenced.
  Fixed by:
  - `allCompanyNames()`/`allAttns()`/`allAddresses()` (`app.py`) union both
    sources (deduped) — used as the `listGetter` for the Company/Attn/
    Address `attachAutocomplete()` calls (QTN2's richboxes) and to refresh
    the plain `#clients` `<datalist>` (INV/DO's non-QTN2 Company input) via
    `refreshClientNamesDatalist()`. Called after every place `CLIENT_RECORDS`
    changes (`loadClientsView`, `importClients`, `actuallyDeleteClient`, the
    picker's lazy fetch, `saveCurrentAsClient`) so Build always reflects the
    latest Clients-tab state without needing a page reload.
  - `CLIENT_RECORDS` now also loads at page init (`loadClientsView()`
    alongside `loadClients()`), not just when the Clients tab or the
    picker is first opened — otherwise Build's autocomplete would be
    missing Clients-tab-only entries until the user happened to visit that
    tab first.
  - `fillFromClientIfBlank(name)`: on every Company edit (`onCompany()`,
    which already fires on every keystroke/paste/autocomplete-pick), if the
    typed name exactly matches a client record (case-insensitive) and
    Attn/Address are still blank, fill them from that record — mirrors what
    the "Client…" picker button already did explicitly
    (`applyClientPick`), but now happens implicitly just from typing/
    picking a known company name, same as the picker. Blank-checked so it
    never clobbers something the user already typed.
  - **Bug fixed in passing**: `saveCurrentAsClient` (the picker's "+ Save
    current info as client" quick-save) only ever sent
    `name/attn/address/phone/email/notes/logo` in its POST body — since
    `api_save_client` writes whatever fields the client sends and defaults
    anything missing to `""`, using this quick-save on an *existing* client
    would have silently wiped their `category`/`landline`/`website`/`trn`
    (exactly the fields the "Import from documents" backfill just spent
    effort filling in). Fixed by carrying those fields over from the
    existing record when one exists, only ever overwriting attn/address
    (the two fields Build actually edits).

## Client Excel export (Settings + Clients tab)

`GET /api/clients-export` (optional `?id=<client id>`) exports the client
database as a real `.xlsx` — `engine.build_clients_workbook(clients)` builds
one workbook layout (`CLIENT_EXPORT_HEADERS`: Company Name/Section/Attn/
Address/PO Box/City/Country/Phone/Landline/Email/Website/TRN/Notes/Last
Updated/Logo — Country is written via `_country_display()`, flag emoji +
full name, using a small `COUNTRY_NAMES` dict that's just enough for a
readable export column; the authoritative full list for the picker lives
client-side, see below) that both call sites share:
- **Settings tab** → "Company Profiles" card → "Export All Client Profiles
  (Excel)" (`exportAllClients()`) exports every client for the current brand.
- **Clients tab** → each card's "Export" button (`exportClient(id)`) exports
  just that one client, filename `<ClientName>.xlsx` (via `engine._slug`).
- **Logo embedding reuses `_insert_photo`** (the same helper that puts item
  photos into generated QTN/INV/DO Excel files) — decodes the client's logo
  data URL and anchors it into the row's Logo column, so the export isn't
  just a flat text dump when a client has a logo saved.
- Both routes are `window.location.href = ...` navigations (not `fetch`), so
  the browser turns them into a normal file download once it sees the
  response's `Content-Disposition: attachment` header — this shows up as
  `net::ERR_ABORTED` in network logs/dev tools, which is expected and not a
  bug (the "navigation" was always going to end as a download, never a page
  load).

## Structured address (PO Box / City / Country + Google Maps) and the card Edit button

- **Explicit Edit button on client cards** (`.clientcardedit`, top-right of
  `.clientcard`, `position:absolute`): the whole card was already clickable
  to edit, but that wasn't discoverable — a visible pencil button makes it
  obvious without changing the whole-card-click behavior (both call the same
  `openClientEditor(id)`, `event.stopPropagation()` on the button so it
  doesn't also trigger the card's own handler).
- **Address split into `address`/`po_box`/`city`/`country`** (previously one
  free-text `address` field holding everything). `country` stores a 2-letter
  code (e.g. `"AE"`); `countryFlag(code)` derives the flag emoji at render
  time from Unicode regional-indicator math
  (`String.fromCodePoint(...[...code].map(ch=>127397+ch.charCodeAt(0)))`) —
  no emoji table to maintain, works for any of the ~190 entries in the
  client-side `COUNTRIES` array.
- **Country picker** (`#countrypicker`, `openCountryPicker`/
  `renderCountryPicker`/`pickCountry`): a searchable popover, same
  `position:fixed` + `getBoundingClientRect()`-positioned pattern as
  `#clientpicker` (the Build-tab quick client picker) — typing filters,
  clicking sets the hidden `#cf-country` input plus the flag/label on the
  trigger button. UAE is listed first in `COUNTRIES` (not alphabetical)
  since this is a UAE-based business and it's the overwhelmingly common
  pick.
- **Google Maps location** (`refreshClientMapPreview()`, called on every
  address/PO-Box/city input and after picking a country): builds a query
  string from whichever of address/PO Box/city/country are filled, and
  shows a keyless embedded map (`https://www.google.com/maps?q=<query>&output=embed`
  — the older `/maps?q=...&output=embed` URL works without an API key,
  unlike the newer Maps Embed API) plus a "Copy Maps Link" button
  (`navigator.clipboard.writeText` of a `/maps/search/?api=1&query=...`
  URL — built for sharing, e.g. pasting into WhatsApp) and an "Open in
  Google Maps" link. Shows an empty-state message instead of an iframe
  when there's nothing to search for yet.
- **Legacy-contact extraction (`engine.py`) now also fills po_box/city/
  country**, and fixed two data-quality problems the user caught by
  inspecting real imported records:
  1. **Company name leaking into `attn`** — e.g. "ATL" the client showed
     attn "ATL ELECTRICALS LLC Giorgio Palermo Unit 608 Business Point
     Tower" (company name AND part of the address, jammed in with the
     actual contact name). Fixed two ways: `_strip_known_company_prefix()`
     removes the trusted company name from the front of the leftover attn
     text when it's a literal (case-insensitive, whitespace-tolerant)
     prefix match — note this is a `re.match`-anchored strip, not the
     word-by-word greedy accumulation an earlier version of this function
     used, which had a bug where once the accumulated text merely *started
     with* the target, it kept accepting every further word forever. And
     address-like fragments (PO Box, a UAE city/country name, or a
     building/unit/floor/tower/villa/plot word *next to a number*) are now
     classified into `address`/`po_box`/`city`/`country` instead of
     falling through to the leftover "attn" pile — "Unit 608 Business
     Point Tower" no longer ends up in Attn.
  2. **Two new false-positive traps found and fixed while building this**:
     requiring the building/unit/floor words to be *adjacent to a number*
     matters — a bare substring search for "building"/"industrial" also
     matches inside ordinary company names ("AL GHAITH BUILDING
     CONSTRUCTION", "GULF INDUSTRIAL SERVICES"), which briefly misfiled
     those company names as an address. And the bare-phone fallback (a
     number with no preceding "Tel:"/"Mob:" label at all) needs to require
     phone-like formatting (`_BARE_PHONE_RE`: a leading "+" or an internal
     separator) — without that, a solid 15-digit TRN/reference number with
     no separators matched the same loose digit-string pattern as a real
     phone number and got misfiled as one.
  - Both the initial jammed-data batch and these two follow-up fixes
    required the same "clear the 7ish contact fields via the normal save
    API, then re-run Import from documents" cycle (never a raw file
    overwrite) to actually correct the already-saved real client records,
    not just the extraction code for future imports.

## Client database storage moved to an external spreadsheet (Settings > Company Profiles > Clients Spreadsheet)

Same philosophy as every document folder in this app now: the user points
`clients_file` at a real `.xlsx` on disk (native file picker via
`/api/browse` with `field=clients_file`, branching to
`filedialog.asksaveasfilename` instead of `askdirectory` — lets the user
either pick an existing spreadsheet or type a brand-new filename to create
one), and that file becomes the actual database — not something living
inside the app.

- **`load_clients`/`save_clients` (`app.py`) branch on `clients_file_path()`**:
  if set, read/write via `engine.read_clients_workbook()` /
  `engine.build_clients_workbook()` directly against that path; if blank,
  fall back to the original `clients/<BRAND>.json` (keeps the feature
  usable out of the box for a brand that hasn't configured a location yet,
  and doubles as the migration source — see below). Every other route
  (`/api/clients`, `-import`, `-export`, `-delete`) already went through
  these two functions, so nothing else needed to change.
- **One workbook layout serves three jobs now**: the Settings "Export All
  Client Profiles" button, the Clients tab's per-card "Export" button, AND
  the live database file itself, all via the same
  `engine.build_clients_workbook()`/`CLIENT_SHEET_HEADERS`. Column A ("ID")
  is a real column — needed so the app can recognize "this row is the same
  client as before" across saves even if a human reorders rows or edits
  other columns by hand in Excel — but `ws.column_dimensions["A"].hidden =
  True`, so a person opening the file just sees a normal sheet starting at
  Company Name.
- **`engine.read_clients_workbook(path)`** is the reverse of
  `build_clients_workbook` — reads the ID/name/etc. columns back into client
  dicts, and reconstructs each row's logo from the embedded image via
  `openpyxl`'s `ws._images`, matching `img.anchor._from.row` (0-indexed) to
  the 1-indexed data row, then `img._data()` + `img.format` to rebuild the
  base64 data URL. Wrapped in a broad `except Exception -> []` — this reads
  a file that could be open in Excel (locked), hand-edited into something
  malformed, or just not there yet, and one bad file shouldn't crash the
  Clients tab.
- **Country round-trips through a name, not a bare code** — `_country_display()`
  writes the full country name into the cell (e.g. "United Arab Emirates"),
  since this is a real file a human opens directly and a bare "AE" is less
  legible than the picker's flag+name is on screen. `_country_code_from_display()`
  reverses it via `_COUNTRY_NAME_TO_CODE` (a name→code map built from the
  same `COUNTRY_NAMES` dict used for display) — falls back to keeping
  whatever raw text is there if it doesn't match a known name, since a user
  might hand-type something non-standard directly into the spreadsheet and
  that should still be usable as free text even though it won't resolve to
  a flag in the picker. `COUNTRY_NAMES` mirrors the client-side `COUNTRIES`
  list in app.py (kept in sync manually — no shared-data mechanism between
  the embedded JS and Python in this single-file-frontend app).
- **First-time migration, never silent data loss**:
  `_maybe_migrate_clients_to_file(brand, old_path, new_path)` runs from both
  `/api/browse` (picking via the native dialog) and `/api/settings` POST
  (pasting a path manually) — if the newly-set path doesn't already exist,
  it seeds the new file from whatever's in the legacy JSON store, so
  switching to file-based storage doesn't look like the client list
  vanished. If the target file *already exists* (the user pointed at a
  spreadsheet they already had, e.g. from a previous Export), it's left
  untouched — that file is authoritative now, not the JSON. The legacy
  JSON itself is never deleted, just stops being read once `clients_file`
  is set, so it doubles as an incidental backup.
- Verified end-to-end against the real 67-client Artemis database in a
  scratch location (never a real F:\ path, per the standing rule about
  this app running on real production data): migration created the file
  correctly, all 67 rows read back byte-for-byte (including a temporary
  test logo image round-tripping through `_insert_photo`/`read_clients_workbook`
  correctly), a new client create + delete round-tripped through the xlsx
  backend, then `clients_file` was reverted to blank and confirmed the app
  fell back to the untouched original JSON with all 67 clients still intact.

## Small fixes bundled with the above

- **Color picker now shows a 🎨 icon** instead of a plain filled swatch
  (which just looked like a black square with the default color) —
  `.rtcolorwrap` overlays the real `<input type=color>` transparently on
  top of a visible palette-emoji `<span>`, so it's still a real native
  color input functionally (click opens the OS color dialog) but reads as
  "this is the color tool" at a glance, the way Photoshop/Illustrator-style
  toolbars use a recognizable icon rather than a raw color swatch.
- **Preview pan tool couldn't reach the left edge when zoomed in** — classic
  CSS gotcha: `.pvpages` used `justify-content:center`, and browsers don't
  let you scroll into a *centered* flex container's start-side overflow
  (only the end side), so once zoomed past the container width the hand
  tool could pan right to reveal the right edge but never left far enough
  to reach the true left edge. Fixed with `justify-content:safe center` —
  centers normally when everything fits, but falls back to reachable
  start-alignment once content overflows (the CSS Box Alignment spec's
  `safe`/`unsafe` keywords exist specifically for this).
- **Status segmented control now has its own white card**, matching every
  other section on the Build tab (Header, Client/Company, Line items,
  etc.) — it was previously a bare `.seg` sitting directly on the page
  background. `id=qtn2-statusseg-top` moved from the inner `.seg` div to
  the new outer `.card` wrapper (so `setType()`'s hide/show toggle still
  hides the whole card, not just the buttons inside it).
- **Clients tab grouping can now split by City as well as Section**
  (`#clientgroupseg`, `setClientGrouping()`) — `renderClientsGrid()`
  generalized to group by either `c.category` or `c.city` depending on
  `CLIENT_GROUPING`, sorted with blank/unset last under an "Unspecified"
  header (mirrors how "Uncategorized" sorts last for Section grouping).
  Originally shipped as Section/**Country**, but swapped to City after real
  use showed Country grouping wasn't useful here — nearly every client is
  UAE-based, so it just produced one giant "United Arab Emirates" bucket
  and an "Unspecified" bucket; City (Dubai vs. Abu Dhabi vs. Sharjah, etc.)
  is the dimension that's actually distinguishing for this business.

## "+ New" escape hatch and Drafts (save in-progress work on any doc type)

- **`startNewDocument()` (`app.py`)** — a `+ New` button next to the type
  tabs, always visible regardless of what's currently loaded. Fixes a real
  navigation trap: `openDoc()` (the All Docs "Open in CS" action) switches
  Build to whatever type/data the opened document has, but there was no
  obvious way back to a blank form afterward — the escape hatch (clicking
  the already-active type tab, which `setType()` already resets on
  non-silent calls) existed but wasn't discoverable. `startNewDocument()`
  is just `setType(TYPE)` — re-running the existing non-silent reset
  explicitly, as a clearly-labeled action instead of a hidden behavior.
- **Drafts**: save whatever's filled in on *any* doc type (QTN/INV/DO/QTN2)
  before hitting Generate, and resume it later — distinct from `EDITING`
  (which tracks overwriting an already-*generated* file) via a separate
  `EDITING_DRAFT` id. Storage is `drafts/<BRAND>.json` (simple internal
  JSON, unlike Clients — drafts are transient working state a user doesn't
  need to open in Excel, so the "keep it outside the system" treatment
  didn't apply here) via `load_drafts`/`save_drafts` and
  `GET/POST /api/drafts`, `POST /api/drafts-delete`.
  - **Per-user drafts** (2026-11-02): every draft record has an `owner`
    (the logged-in username, set on each save). `GET /api/drafts`, the
    delete endpoint and its response only see the current user's own
    drafts (`_visible_drafts()` / `_draft_visible()`), case-insensitive.
    Drafts saved before this change have no owner: they stay visible to
    everyone and the next user who saves one (autosave included) claims
    it. A save that hits someone else's draft id never overwrites it; it
    gets a fresh id for the current user instead.
  - `collectDocData()` (`app.py`) is the single source of "what a
    document's form state is" — extracted out of `generate()` so both it
    and `saveDraftFromForm()` build the exact same payload shape
    (header fields, items, discount/vat, QTN2's attn/address/status),
    instead of maintaining two copies that could drift apart.
  - **UI**: a `Drafts` button (next to `+ New`) opens a popover — same
    `position:fixed` + `getBoundingClientRect()` popover pattern as the
    client/country pickers, reusing their `.clientpicker`/`.cplist`/`.cpitem`
    CSS classes directly rather than defining new ones — listing saved
    drafts (sorted newest-first) with a per-row delete `✕` and a
    "+ Save current as draft" button that calls `saveDraftFromForm()`.
  - `loadDraft(id)` mirrors `openDoc()`'s field-population logic (`setType`,
    `setFieldVal` over `HEAD[type]`, items, QTN2 extras) plus a new
    `restoreDiscVat(discount, vat)` — the inverse of `collectDiscVat()`,
    reconstructing the Discount & VAT card's checkbox/mode-seg/value-input
    state from the saved `{enabled, mode, value}` shape (target mode sets
    `discMode='target'` with a plain number; percent/fixed both live under
    `discMode='amount'`, differing only by whether the value string has a
    trailing `%`).
  - **Lifecycle**: loading a draft sets the page title to "Draft: …" and
    leaves `EDITING` (the overwrite-on-Generate target) at `null` — a draft
    isn't a real file yet. Once `generate()` succeeds, if `EDITING_DRAFT`
    was set it auto-deletes that draft (its job is done, it's now a real
    document) via the same `deleteDraft()` the picker's `✕` button uses,
    just called without a click event. `EDITING_DRAFT` is also cleared
    (without deleting anything) by `startNewDocument()` and `openDoc()`, so
    abandoning a loaded draft to start something else doesn't leave stale
    state around.
  - Verified end-to-end: save → reload page (clearing all JS state) →
    reopen via the picker → every field including a `target`-mode discount
    came back exactly as saved; delete removes it from `drafts/ARTEMIS.json`
    immediately.
  - **Finished documents no longer come back as drafts** (2026-12-04).
    Generate deleted the draft, then the 5s autosave saw a filled form with
    no draft id and saved the whole document again as a new draft (Edy had
    19 datasheet drafts, 15 of them exact copies of generated datasheets).
    Opening a document via Edit did the same. `CLEAN_SIG` (JS) holds the
    form as last generated/opened (`docSig()`, per tab as `tab.cleanSig`);
    `autosaveDraft`/the beacon/`closeDocTab` skip while the form matches it.
    `GENERATING` pauses autosave during Generate, `GEN_SEQ` deletes a save
    that was in flight when Generate finished, and the server ignores saves
    to an id Generate already removed (`_GRADUATED_DRAFT_IDS`).
  - **Clear finished drafts**: `GET /api/drafts-finished` /
    `POST /api/drafts-clear-finished` (`_draft_finished_doc`). A draft is
    finished when a generated doc of the same type + name (+ number outside
    CAT) holds exactly its content (sidecar, ignoring `replace` and
    `input_history`) or was saved after the draft's last change. The Drafts
    picker and the launch "Unfinished Drafts" box show "N drafts are already
    saved as documents. Clear them", which moves them to the Recycle Bin.

## Product Builder — compose an item description from its datasheet's own option tables

Instead of typing a product code from memory, matching a line item's
description to a datasheet (already-existing feature — see
`match_datasheets`) now also unlocks a "🛠 Build" button that reads that
datasheet's own spec tables and lets the user pick Wattage/CCT/Beam Angle/
Size/Finish Color/Controls from dropdowns, then composes both a
human-readable description line and a `CODE:` line, ready to insert.

- **Why this was even possible**: sampled ~5 real datasheets across
  different product categories (downlights, wall washers, spotlights)
  *before* writing any regex, and found the whole catalog follows one real
  convention — a "Technical Specifications" block with labeled option
  groups, and an "Ordering Code Example: SLAQU-5W-D2-30-12-22-ND-WH" line
  that hands you the model-code prefix directly. This is what makes
  `engine.extract_product_options()` (in `engine.py`, next to
  `match_datasheets`) more than a shot in the dark.
- **How the regexes work**: PyMuPDF's plain-text extraction from a PDF
  table collapses all column structure, but turns each cell into its own
  line — so a spec table's "code / value" pairs (e.g. `"30\n3000K"` for
  CCT, `"WH\nWhite"` for color, `"ND\nNon-dimmable"` for controls) reliably
  end up as two *adjacent* lines. Every pair-extracting regex
  (`_CCT_PAIR_RE`, `_BEAM_PAIR_RE`, `_CONTROL_PAIR_RE`, `_COLOR_PAIR_RE`)
  anchors on exactly that adjacency with `re.M` + `^...$\n^...$`, rather
  than trying to parse real table structure (which the extracted text
  doesn't have anymore). The model prefix and `order_code_example` come
  straight from splitting the "Ordering Code Example" line on its first
  `-`, since that line is reliably present verbatim.
- **This is heuristic, not a real PDF-table parser** — same "best-effort,
  never guess a category that isn't confidently found" philosophy as
  `extract_legacy_contact`. One of the 5 sampled datasheets (DONI.pdf) had
  its first Technical-Specifications section extract as garbled
  single-character lines (an embedded-font quirk in that specific source
  file) and came back with no `wattage`/`ip_rating` — but its CCT/Beam
  Angle/Controls/Color/Size/model/order-code, which live further down in a
  cleanly-extracted section of the same file, all still worked. The UI
  just omits a dropdown for whatever category wasn't found (`pbSelectRow`
  returns `''` for an empty/missing list) rather than erroring — the user
  can still type the description by hand, or open the datasheet itself
  (the existing 📄 pill, unchanged) to read it visually.
- **Size is a flat list, not mapped to a specific wattage** — real
  datasheets group multiple wattages under one cutout/dimension (e.g.
  AQUA's 5-7W share a `90×70mm` housing, 18-24W share `190×75mm`), and
  PyMuPDF's linear text doesn't preserve which table row a given size
  belonged to reliably enough to auto-pair them. `_SIZE_RE` just collects
  every distinct `NNN×NNNmm`-shaped token found anywhere in the document;
  the user cross-checks against the datasheet (still one click away) if
  the precise wattage↔size pairing matters for a given order.
- **Route**: `GET /api/product-options?rel=<datasheet path>` (reuses
  `_resolve_datasheet_pdf`, same resolution/validation as `/datasheet` and
  `/datasheet-thumb`) → `engine.extract_product_options(pdf_path)`.
- **UI** (`#productbuilder` modal, reuses `.clientmodal`/`.clientmodalbox`/
  `.clientmodalbar`/`.clientmodalbody` chrome — no new modal CSS needed):
  `openProductBuilder(itemIndex, rel, name)` fetches the options and calls
  `renderProductBuilderBody()`, which builds one `<select>` per category
  that came back non-empty via `pbSelectRow()`. `updateProductBuilderPreview()`
  recomputes `composeProductBuilderText()` (model + wattage + CCT + beam +
  IP + color on the first line, `CODE:` line built from whichever
  code-halves of the pairs are available) on every dropdown change.
  "Insert into Description" writes straight into `items[i].description`.
  **The QTN2-vs-textarea distinction already established elsewhere in this
  file applies here too**: QTN2's description cell is a contenteditable
  richbox (needs real `<br>` tags for line breaks), every other type is a
  plain `<textarea>` (a literal `\n` already renders as a line break there)
  — `insertProductBuilderDescription()` branches on `TYPE==='QTN2'` to
  `escHtml(text).replace(/\n/g,'<br>')` vs. the raw text, exactly like
  `collectQtn2Extra()`'s composed-address handling.
- **The "Build" button sits right next to the "📄 <name>" preview pill,
  inside that item's own card** (`itemCardHtml()` builds both from
  `it.datasheets` directly — see the card-layout section below; there's no
  separate Datasheets card/panel anymore, that got folded into each item).
- Verified end-to-end against real catalog files (AQUA.pdf): matched →
  built (12W/3000K/38°/White) → inserted → correctly appeared in the live
  QTN2 PDF preview with a real `<br>` between the description and CODE
  line; separately confirmed the plain-textarea (INV) path produces a
  literal `\n` instead, as intended.
- **Product Builder dropdowns now have a "Custom…" option** (`onPbSelectChange`),
  same interaction pattern as the existing Unit dropdown's Custom entry —
  swaps that one `<select>` for a text `<input>` in place (never
  `window.prompt()`, which is documented elsewhere in this file as a
  silent no-op in this environment). Picked values now come in three
  possible shapes (bare string like `"12W"`, a `[code, label]` pair like
  `["30", "3000K"]`, or `{custom: "..."}`), so `pbSelected()`/`pbLabel()`/
  `pbCode()` normalize all three instead of `composeProductBuilderText()`
  needing to know which one it's holding.
  - **Going custom used to be a one-way trip** (caught immediately after
    shipping, by the user) — the input permanently replaced the select
    with no way back to the option list for that category. Fixed with a
    `PB_ROWS` registry (`id -> {label, list, fmt}`, populated by
    `pbSelectRow` as it builds each row) so `revertPbCustom(id)` can
    rebuild *just that one row's* `<select>` from scratch (`pbSelectInner(id)`)
    without touching any other field's current selection — the naive fix
    (re-render the whole builder body) would have reset every other
    dropdown back to its first option too, silently discarding whatever
    else the user had already picked. The custom `<input>` gets a small
    "▾" button next to it for this.
- **A "Find Product" step now exists before "Build"** — see the Line Items
  card-layout section below for the full picture; the short version is
  that Item Description's job changed from "type anything, hope it
  auto-matches a datasheet" to "search the catalog on purpose, then
  configure what you found," with manual typing kept as a fallback for
  anything not in the catalog.
- **Build vs. Edit is state-aware, not a fixed label**: `isProductBuilt(desc)`
  (a one-line `/CODE:/i` test — matches both the app's own composed
  descriptions and the pre-existing real convention historical descriptions
  already used, e.g. `"...CODE:SLCEL-10W-30"`) decides whether a datasheet's
  pill reads "🛠 Build — Name" (nothing configured yet) or "✏️ Edit — Name"
  (re-opening what's already there) — same check drives both the item
  card's pill label and the Product Builder modal's own title, so they
  never disagree. The 📄-preview action moved to its own small icon-only
  button (`.dspillicon`) right after Build/Edit, rather than sitting
  between "Find Product" and "Build" as two visually-equal buttons — Find
  and Build/Edit are the two actions that matter and read as a pair now;
  preview is secondary.
- **More breathing room between item cards**: `.itemslist`'s `gap` (10px →
  18px) and the list's `margin-bottom` before the "+ Add Line Item" bar —
  the cards' own borders were getting lost against each other at the
  tighter spacing.

## Build tab: PO Box/City/Country, preview toolbar order, line items layout

- **Preview toolbar reordered**: `Fit` moved next to the hand-tool button
  (start of the toolbar), ahead of Single/Double — grouping the two "reset/
  control how you're viewing this" actions together, separate from the
  zoom level controls (−/100%/+) that follow Single/Double. Pure markup
  reorder, no behavior change.
- **Line Items rewritten from a `<table>` to a stack of item cards**
  (`renderItems()`/`itemCardHtml()`, `#itemslist` instead of `<table
  class=it>`/`#itbody`/`#ithead` — `renderItemHead()` is gone entirely,
  there's no header row to build since every field now carries its own
  inline `<label>`). Each `.itemcard` is: a compact top row (photo
  thumbnail, Type input if the doc type has one, Remove `×` — all
  small/inline), a "find" row (🔍 Find Product button + any matched
  datasheet's 📄/🛠 pills), the description itself (full-width, richbox
  for QTN2 / textarea otherwise — the same distinction as before, just
  wider and less cramped now that it isn't squeezed into one column of a
  7-column table), and a bottom row of whatever non-photo/description/type
  fields that doc type actually has (Unit + Qty + Price for QTN/QTN2/INV;
  Unit + LPO Qty + Prev. Delivery + Delivered for DO) via `COLS[TYPE]`,
  same generic-over-doc-type approach the old table used.
  - **"+ Add Line Item" is a full-width dashed bar** below the card stack
    (`.additembar`), not a small button — closer to how Word/Notion-style
    "add a row" affordances read as an obvious, easy target rather than a
    small button tucked in a card header.
  - **The Datasheets card is gone** — its pills (📄 preview / 🛠 Build) now
    render directly inside the item card they belong to (`it.datasheets`
    read straight off each item in `itemCardHtml`), so there's no separate
    section to scroll to just to find the button for the item you're
    already looking at.
  - **"Find Product" (`openProductFinder`/`pickProduct`) is the new front
    door**: a `.clientpicker`-style popover (search + list, reusing
    `.cplist`/`.cpitem`, same as the client/country/draft pickers) listing
    every product in the datasheet catalog (`GET /api/product-list` →
    `engine.list_datasheet_products()`, a flat name-sorted dedupe over the
    same catalog index `match_datasheets` already builds). Picking one:
    attaches that datasheet to the item, fills the description with just
    the product name **only if the description is still blank** (never
    clobbers text someone already typed), and immediately opens the
    Product Builder for it — "find, then build" as one continuous action,
    not two things the user has to remember to do separately. Typing a
    description by hand and letting it auto-match (the original mechanism)
    still works unchanged for anything not worth browsing the catalog for.
- **Build's Client/Company card now has the same PO Box/City/Country split
  as the Clients editor** (QTN2 only, same restriction as Attn/Address
  already had) — `#customer_pobox`/`#customer_city` plain inputs plus a
  `#customer-countrybtn` Country picker, deliberately **without** the
  Google Maps location block (not relevant to what gets printed on a
  document, unlike the Clients tab where it's for finding/sharing an
  address).
  - **Country picker generalized to multiple targets** instead of being
    hardcoded to the Client editor's `cf-*` fields — `countryPickerTarget`
    (a module-level variable, same pattern as `richFocused` for the rich-
    text toolbar or `countryPickerTarget` itself) tracks which caller
    opened it. `openCountryPicker(ev, target)` takes an optional second
    arg (`'customer'` from Build, defaults to `'cf'` from the Client
    editor); `setCountryValue(prefix, code)` and `pickCountry(code)` route
    through it. Every target's fields must follow `<prefix>-country`/
    `-countryflag`/`-countrylabel`/`-countrybtn` naming (note the Build
    tab's other customer fields use underscores — `customer_pobox`,
    `customer_attn` — but the *country* ones specifically use hyphens,
    `customer-country`, to fit this shared prefix+suffix scheme).
  - **The PDF only has one Address slot, so PO Box/City/Country are
    composed into `customer_address` at collection time**, not sent as
    separate template fields — `composedCustomerAddress()` appends
    `PO Box X, City, Country Name` as a second line (`<br>`-separated) onto
    whatever's in the Address richbox, only when at least one of the three
    is filled in. **Critical gotcha this created**: the composed string
    must never be fed back into the Address box itself (e.g. when
    restoring a saved draft) — doing so and then re-composing again would
    print the PO Box/City/Country line twice. `collectQtn2Extra()` returns
    *both* `customer_address` (composed, sent to the PDF renderer) and
    `customer_address_raw` (just the box's own text, used only to restore
    the Address field itself in `loadDraft()`) to keep these separate.
  - **Every existing Client↔Build sync point updated to carry the three
    new fields alongside attn/address**: `setBuildAddressExtras(c)` is the
    shared helper (sets `customer_pobox`/`customer_city`/country from a
    client record) called by `fillFromClientIfBlank` (blank-check gated,
    like attn/address), `useClientInBuild`, and `applyClientPick`
    (unconditional, like attn/address there). `saveCurrentAsClient` now
    also reads them from the Build fields when `TYPE==='QTN2'`, falling
    back to the existing client's values otherwise — same "never silently
    wipe a field Build doesn't edit" reasoning already documented for
    category/landline/website/trn.
  - Verified end-to-end: composed address renders correctly in the live
    PDF preview; save-as-draft → reload confirmed the raw/composed split
    prevents double-printing the PO Box/City/Country line; Client editor's
    own country picker (`cf` target) still works unaffected by the
    generalization.

## Rich text on QTN2's free-text fields

Company, Attn, Address, Project, Area, and each line item's Item Description
(QTN2 / new Quotation only — not QTN/INV/DO, which still use plain
`<input>`/`<textarea>` since the xlsx pipeline has no equivalent rich-text
support) support Bold/Italic/Underline/Strikethrough/Color via a shared
floating toolbar (`#richtoolbar`, `richCmd()` in `app.py`'s JS).

- **Why contenteditable, not `<textarea>`**: only a `contenteditable` element
  can hold inline formatting tags (`<b>`, `<i>`, `<u>`, `<strike>`,
  `<font color=...>`). These fields are `.richbox` divs; `document.execCommand`
  (still functional in Chromium despite being deprecated) applies the actual
  formatting. `richText(el)` reads `el.innerHTML` back out (normalizing an
  empty contenteditable's stray `<br>` to `''`).
- **One shared toolbar, not one per box**: `richFocused` tracks whichever
  richbox last had focus; toolbar buttons use `onmousedown="event.preventDefault()"`
  so clicking them doesn't blur the richbox first. The color `<input
  type=color>` is the one exception — it's a native popup that *does* steal
  focus no matter what, so `selectionchange` continuously snapshots the live
  selection into `richRange` while a richbox is focused, and `richCmd`
  restores that saved range before running `execCommand` even if focus
  bounced away to the color picker and back.
  - **Real bug this caused**: the `focusout` handler that hides the toolbar
    only checked `document.activeElement !== richFocused` — so the instant
    focus moved to the color `<input>` (which lives *inside* the toolbar),
    the toolbar hid itself out from under the color picker the user was
    about to use. Fixed by also checking
    `!$('richtoolbar').contains(document.activeElement)`, and by listening
    for `focusout` on the toolbar itself (not just the richbox) so the
    toolbar still hides correctly once focus later leaves the color input
    for something outside both. The color input also uses `onchange`
    (fires once, when picking finishes) rather than `oninput` (fires
    continuously while dragging), since `execCommand`, run repeatedly
    against a range that a prior call already mutated, is asking for
    trouble.
  - **Recently-used color swatches** (`RECENT_COLORS`, `renderRichSwatches`/
    `pinRichColor` — `#richswatches` in the toolbar): one-click reuse for
    colors you've already picked, so you don't have to reopen the native
    picker for the same color twice. Seeded with 5 sensible defaults on a
    fresh browser (ink/amber/red/blue/green); picking any new color via
    `#richcolor`'s `onchange` pins it to the front (deduped, capped at 6),
    persisted in `localStorage['cs_recentColors']` so it survives reloads.
- **Native `<datalist>` doesn't work on `contenteditable`** — only on
  `<input>`. Converting Company/Attn/Address/Project to richboxes would have
  silently killed the autocomplete-prediction feature built the session
  before this one. Fixed with a small hand-rolled `attachAutocomplete(el,
  listGetter)` (filtered popup, click/arrow-keys/Enter to pick) reusing the
  same `CLIENTS`/`PROJECTS`/`ATTNS`/`ADDRESSES` arrays `loadClients()` already
  fetches. QTN/INV/DO's plain Company/Project inputs still use the real
  `<datalist>` (`#clients`/`#projects`) — both mechanisms coexist.
- **Company is two elements, not one**: `#company` (plain input, used by
  QTN/INV/DO) and `#company-rich` (richbox, used by QTN2) sit side by side;
  `setType()` toggles which is visible via `.hide`, and `companyVal()`/
  `setCompanyVal()` read/write whichever is active. Project/Area and Item
  Description don't need this duplication since `renderHead()`/`renderItems()`
  already regenerate their markup fresh per type — they just emit a richbox
  instead of a plain input/textarea when `TYPE==='QTN2'`.
- **`engine._slug()` strips HTML tags first, not just `<`/`>`** — a real bug
  caught during testing: stripping only angle brackets left the tag *name*
  behind as ordinary text (`"<b>Foo</b>"` slugged to `"bFoo-b"`, since `b` is
  alphanumeric and passed the whitelist filter once the brackets were gone).
  Any future field that can carry rich HTML and also feeds a filename must
  go through `_slug()` (or something that strips `<[^>]*>` first) — never
  assume angle-bracket-stripping alone is enough.
- Jinja2's `Environment` here has `autoescape=False` (the default) — rich
  HTML renders as real markup in the PDF, not escaped text. That's
  intentional and required for this feature; don't "fix" it by turning
  autoescape on without also marking these fields `|safe`.

## Pixel-fidelity HTML document pipeline (QTN2, and future doc types)

A professional design handoff ("Company Templates Rebuild") specced 10 new
business documents as high-fidelity HTML/CSS mockups (Google-Fonts
typography, gradients, pill badges, `border-radius`) that Excel/openpyxl
cannot reproduce. Rather than reskin the xlsx pipeline, these are recreated
as **real HTML rendered to PDF via headless Chromium (Playwright)** — a
second pipeline living alongside the xlsx one, registered per doc type via
`engine.HTML_DOC_TYPES`. Only **Quotation → `QTN2`** is built so far; the
other 9 (Proforma Invoice, Tax Invoice, Credit Note, Payment Receipt,
Statement of Account, Delivery Note, Purchase Order, Material Request, Job
Completion Certificate) are a deliberate follow-up, not yet started. The
original design-pack files (for reference when doing the next one) aren't in
the repo — they came from `Company Templates Rebuild.zip`, unzipped to a
scratch temp dir during that session; ask the user for the zip again if it's
needed and no longer around.

**`QTN2` is now *the* Quotation** — the old xlsx-based Quotation creation UI
(`#typeseg`'s old "Quotation"/`QTN` button) has been removed from Build, and
`QTN2` is the default type on load (`setType('QTN2')` in the init line).
`QTN`'s code, template, and folder setting are all still fully in place and
untouched — deliberately *disconnected from the create-new UI, not
deleted* — so:
- **All Docs still fully browses/previews/opens the thousands of existing
  legacy Excel quotations** (`qtn_folder`, relabeled "Quotations (Legacy
  Excel)" in Settings to distinguish it from the new `qtn2_folder`
  "Quotations (PDF)").
- **"Open in CS" on a legacy QTN file still works** even with no `QTN`
  button in `#typeseg` — `setType('QTN', true)` doesn't require a matching
  tab button to exist, it just drives `HEAD`/`COLS`/`LABEL` lookups by key,
  so `openDoc()` sets `TYPE='QTN'` and the form renders correctly with no
  tab visibly highlighted (a deliberate, acceptable quirk — you're in an
  editing mode that isn't one of the three create-new tabs).
- If old-style Quotation creation ever needs to come back (or needs
  removing for real), the button markup is the only thing that was deleted;
  everything else (`engine.fill_quotation`, `templates/<BRAND>/QTN.xlsx`,
  `HEAD.QTN`/`COLS.QTN`/`LABEL.QTN`, `FOLDER_KEYS.QTN`) is intact.

- **PDF-only, no xlsx**: `QTN2` (and any future doc in `HTML_DOC_TYPES`) has
  no spreadsheet twin — `/api/generate` and `/api/preview-draft` in `app.py`
  branch on `doc_type in engine.HTML_DOC_TYPES` to call
  `html_engine.RENDERERS[doc_type](...)` instead of
  `engine.FILLERS`/`engine.to_pdf`. The resulting PDF still feeds the *same*
  `engine.to_png_pages` call as the xlsx path, so the multi-page live
  preview (zoom/pan/double-page/resizer) needed **zero** changes — it's
  generic over "a PDF landed in `_cs_draft/`", regardless of which engine
  produced it.
- **Template porting pattern**: the design pack's own `<x-dc>`/`support.js`/
  `<sc-for>`/`<sc-if>` scaffolding is the *design tool's* preview harness —
  explicitly not for production (its own README says so). What *is* reused
  verbatim is `doc-page.js` (copied into `static/doc_html/`): a
  framework-free custom element that repeats a header/footer on every
  printed page via `@page{margin:0}` + a table with repeating
  `<thead>/<tfoot>` spacers. That trick works unmodified under headless
  Chromium, so `templates_html/quotation.html` still uses a real
  `<doc-page size=a4 margin=13mm>` element — only the design tool's own
  templating layer was swapped for Jinja2 (`{{ field }}`/`{% for %}` map
  almost 1:1 onto the mockup's own `{{ }}`/`<sc-for>` syntax already).
- **Playwright + Flask threading gotcha**: Playwright's *sync* API is pinned
  to the thread that started it. A tempting "launch once, reuse the
  browser" module-level singleton (mirroring `engine._find_soffice()`)
  breaks with `cannot switch to a different thread` the moment Flask's dev
  server handles two requests on different threads. `html_engine.render_pdf`
  instead runs the whole `sync_playwright()` start→render→close lifecycle
  inside one call — costs a Chromium launch per render (~hundreds of ms) but
  is correct regardless of threading. Don't reintroduce a cached
  browser/playwright instance without solving that properly first.
- **Company masthead info** (`html_engine.COMPANY_INFO`) is hardcoded for
  Artemis only for now, matching the design pack (name/P.O. box/phone/TRN) —
  unlike the xlsx pipeline's per-brand template files, there's no per-brand
  config UI for this yet. Fine while only Artemis uses `QTN2`; revisit if
  another brand needs its own HTML-pipeline documents.
- **Discount & VAT math is duplicated, deliberately**: `html_engine.compute_totals`
  reimplements the same percent/fixed/target-price rules as the xlsx path's
  `engine._write_summary_block` (see below), in plain Python since there's no
  spreadsheet formula engine here. If the discount/VAT rules ever change,
  both places need updating.
- **Fonts load from Google Fonts at render time** (this machine has normal
  internet access) — not self-hosted. If offline reliability ever matters,
  download Archivo/IBM Plex Sans once and swap the `<link>` tags in
  `templates_html/*.html` for local `@font-face` rules.
- **No round-trip editing yet**: reopening a saved `QTN2` PDF via "Open in
  CS" only offers the generic page-1 preview (`editable` is correctly
  `False` since `QTN2` isn't in `engine.FILLERS`) — there's no form
  repopulation like xlsx docs get. Deliberately out of scope for the first
  pass.
- **JSON sidecar** (`engine.save_sidecar`/`read_sidecar_items`,
  `<stem>.json` next to the `.pdf`): `HTML_DOC_TYPES` have no `.xlsx` to read
  line items back out of the way `read_items_from_doc` does for QTN/INV, so
  `/api/generate` saves the exact generation payload as a small JSON file
  alongside the PDF. Currently only powers "previous quotations for this
  company" (`previous_for_company` matches on `.pdf` instead of `.xlsx` for
  these types) — it's not read anywhere else yet, but it's there if
  round-trip editing gets built later.
- Numbers rendered into the template go through `html_engine.num_display`
  (qty — whole numbers show as `20`, not `20.0`) and `money` (2dp,
  thousands-separated) as appropriate; dates go through a local `_fmt_date`
  wrapping `engine._fmt_date` (`DD.MM.YYYY`, matching the xlsx pipeline) —
  don't pass raw form values straight into the template.
- Filename convention regexes (`engine._FN_RE`/`_FN_RE_BRANDED`) had to be
  loosened from `[A-Za-z]+` to `[A-Za-z]+\d*` for the type token to allow
  `QTN2` — worth remembering if another numbered type code gets added.

## Known gaps / not yet done

- ADS and Watt Electricals have no folders or templates configured.
- `templates_folder` (per-brand external template override) exists in
  config/code but hasn't been exercised with a real external folder yet.
- The F: drive (where Sololuce's catalogs live) has intermittently dropped
  its connection during past sessions — `os.walk`-based scanning already
  degrades gracefully (skips unreachable subfolders) rather than crashing.
- 9 of the 10 design-pack documents (everything except Quotation/`QTN2`)
  haven't been built yet — see "Pixel-fidelity HTML document pipeline" above.
- Client logos are stored full-size as uploaded (no client-side resize/
  compression before base64-encoding) — fine for the expected scale, but a
  user uploading several large, high-res logos could bloat
  `clients/<BRAND>.json` noticeably. Worth adding a canvas-based downscale
  on upload if that becomes a real problem.

## Line-item card gap, Clients Country/City grouping, "+ New" dead-end fixes

- **The item-card gap CSS was correct but never applied**: the previous
  pass added `.itemslist{gap:18px;margin-bottom:18px}` but the actual
  `<div id=itemslist>` markup never had `class=itemslist` on it — so none
  of that spacing rendered, and the cards visually ran together with no
  breathing room before the "+ Add Line Item" bar. Fixed by adding the
  missing class to the element. Lesson: when a CSS-only "fix" doesn't show
  up live, check that the selector is actually attached to the markup
  before assuming the rule itself is wrong.
- **Clients grouping "Section" replaced with "Country"**: the toggle used
  to group by `c.category` (a free-text "Section" field like Contractor/
  Consultant/Government) or `c.city`. Per the user's request this became
  **Country** (grouping on the existing `c.country` field, already
  populated via the Country picker) and **City**, side by side — the old
  `category` grouping mode is gone (the `cf-category`/"Section" field on
  the client editor itself is untouched, it's just no longer one of the
  two grouping tabs).
- **"+ New" was a dead end when editing a legacy `QTN` file**: opening an
  existing legacy-Excel quotation for edit/import (`openDoc()`) sets
  `TYPE='QTN'`, but the visible type segmented control only has buttons
  for `QTN2`/`INV`/`DO` — `QTN` (the old xlsx pipeline, superseded by QTN2
  for new documents but still openable from All Docs) has no tab of its
  own. That left the control showing *no* active tab, and — the actual
  bug — pressing "+ New" called `setType(TYPE)`, i.e. `setType('QTN')`,
  which silently rebuilt another blank **legacy QTN** form: still no tab
  lit up, so the user had no way to tell anything had happened and no
  path back to a normal, visibly-selected document type. Fixed with a
  `VISIBLE_TYPES=['QTN2','INV','DO']` allowlist: `startNewDocument()` now
  falls back to `QTN2` whenever the current `TYPE` isn't one of the three
  tabs the user can actually click, so "+ New" always lands on a real,
  highlighted tab instead of silently re-entering the same orphaned state.

## "Open in CS" is now its own full-window editing mode, not the Build tab

The `startNewDocument()`/`VISIBLE_TYPES` fix above patched the symptom (no
way back out), but the user then asked for the real fix: editing an
existing document shouldn't share the Build tab/state at all — it should
feel like its own dedicated mode, "similar to Build option, just more
detailed editing," as a separate window.

- **`#buildwrap`** is the existing Build `.wrap` (type tabs, header,
  client/company, line items, discount/VAT, Generate button, and the live
  preview pane) — now given an id so it can be *moved* between two hosts
  rather than duplicated. Vanilla single-file inline-script apps like this
  one can't easily run two independent copies of the same form (every
  field is a hardcoded global id like `#company`/`#itemslist`), so
  re-parenting the one real copy of the DOM subtree is the trick that
  gets a genuinely separate mode without rewriting the whole form as a
  parameterized component.
- **`#editmodal`** is a new full-screen overlay (`position:fixed;inset:0`,
  same pattern as `#csmodal`/`#productbuilder`) with its own bar (a plain
  "Editing/Import — <label>" title + a single Close button) and an empty
  `#editmodalbody` slot.
- **`enterDocEditMode(label)`**: sets the modal's title, `appendChild`s
  `#buildwrap` into `#editmodalbody` (moving it out of the normal Build
  tab), hides `#modebar` (the type-tabs/Drafts/+New bar — irrelevant once
  you're editing one specific existing file rather than choosing what to
  create), and shows the modal. Crucially this does **not** call
  `view('build')` — whatever tab was showing underneath (typically All
  Docs) stays exactly as it was, so the modal is a true overlay, not a
  navigation.
- **`exitEditMode()`** (bound to the modal's Close button) reverses it:
  moves `#buildwrap` back into `#v-build`, re-shows `#modebar`, hides the
  modal, and calls `setType('QTN2')` to fully reset the form — so closing
  the editor always leaves Build in a clean, blank state rather than
  carrying over whatever was being edited.
- **`openDoc(rel)`** (the xlsx-backed "Open in CS" path — legacy `QTN`,
  `INV`, `DO`) is unchanged apart from swapping `view('build')` for
  `enterDocEditMode(label)` at the end; all the existing field-population
  logic (`HEAD[...].forEach`, `renderItems()`, `matchPhotoForItem`,
  `matchDatasheetsForItem`, `setPreviewImage`/`schedulePreview`) still
  targets the same ids, which now just happen to live inside the modal.
- **`openCS(rel)`** (the read-only thumbnail preview for PDF-only docs
  that have no xlsx to edit, e.g. `QTN2` or a `DO` without a spreadsheet)
  is untouched — that's a genuinely different, simpler case (just a
  picture of page 1) and still uses the original `#csmodal`.
- Verified against real production files (read-only — no Generate/Save
  was run against F:\ data, per the standing rule): opened an INV via
  "Open in CS" from All Docs → full-window editor appeared with no type
  tabs, header/line items populated correctly, live preview rendering;
  clicked Close → landed back on All Docs exactly as it was; switched to
  Build tab → confirmed it was a fresh, untouched "New Quotation" (QTN2
  tab active) rather than showing leftover edit state; separately
  confirmed a PDF-only DO's "Open in CS" still opens the old read-only
  `#csmodal` thumbnail unchanged.

## Edit mode: keep the real document as-is until the user actually changes something

The user's follow-up after the full-window editor above: don't touch the
document's own information or template on open — show it exactly as it
is, and only start doing anything "live" once the user actually edits a
field. Two real gaps surfaced here, both in `/api/doc`'s "best-effort
import" branch (used for any `.xlsx` that doesn't match the app's own
generated filename convention — i.e. almost every real historical file,
since they predate this app and use older/looser naming):

- **Wrong doc type, blank header, for real historical files.** The
  branch used to hardcode `doc_type = "QTN"` whenever `parse_filename`
  failed (which it does for anything not shaped like
  `TYPE_NUMBER_R{rev}_COMPANY_PROJECT_DATE.ext`), and left `number`/
  `date`/`company`/`project` all blank. In practice this meant opening a
  real legacy **Tax Invoice** like `ARTEMIS_ TAX INVOICE-10147_LTS_...xlsx`
  via "Open in CS" silently mislabeled it as a Quotation internally (wrong
  header fields shown) with every field empty — even though the All Docs
  listing, one screen over, already correctly showed it as "INV 10147"
  grouped under "LTS". That's because `scan_all`/`index_folder` (which
  power the listing) already run a generic keyword guesser
  (`engine._guess_type`, matching QTN/INV/DO/LPO/PO keywords in the
  filename) for anything `parse_filename` can't parse, but `/api/doc` had
  never been wired to the same guesser — same underlying file, two
  different, disagreeing interpretations. Fixed by reusing
  `engine._guess_type`/`_guess_number`/`_guess_date` (the exact same
  fallbacks `scan_all` already uses) plus the on-disk top-level folder
  name as the company (`rel.split("/")[0]`, matching how `scan_all`
  derives `company_label` for unmatched files) — so `/api/doc` and the
  All Docs listing now agree, and only genuinely unknowable fields
  (project, area) are left blank rather than guessed outright, keeping
  the existing "best-effort, never guess, user reviews" philosophy intact.
- **The preview switched templates before the user touched anything.**
  `openDoc()` used to call `schedulePreview()` immediately for any
  imported (non-`editable`) doc — which re-renders a brand-new preview
  from the app's own live template using whatever (often still-blank)
  header data had loaded, discarding the view of the actual original file
  before the user had done anything. Fixed by always calling
  `setPreviewImage('/cs-thumb?f=...')` on open (the real file's own
  thumbnail, exactly like the non-imported path already did) and never
  calling `schedulePreview()` proactively — the existing per-field
  `oninput`/`onchange` handlers already call `schedulePreview()` the
  moment the user changes anything, so the switch to the live template
  preview now happens exactly when it should and not before.
- Verified against a real historical Tax Invoice (`ARTEMIS_ TAX
  INVOICE-10147_LTS_...xlsx`, read-only — no Generate/Save run against
  F:\ data): opening it now shows "Import Tax Invoice 10147" (correct
  type), INV Number/Date auto-filled from the filename, Company
  auto-filled as "LTS" from the folder, and the preview pane showing the
  actual original invoice image untouched; typing into the Project field
  correctly triggered the switch to the live re-rendered template preview
  a moment later, confirming the "wait for a real edit" behavior without
  breaking normal editing.

## "Open in CS" can now edit a Delivery Order that only exists as a PDF

Follow-up request: PDF-only documents were still stuck behind the
read-only `#csmodal` thumbnail. Scoped this specifically to **Delivery
Orders** rather than all PDF-only files, for a real reason found while
investigating: the DO/QTN/INV folders (walked recursively by
`scan_all`) are full of unrelated PDFs sharing the same tree — client
drawings, LPOs, datasheets — and DOs are the one type this business
routinely keeps *only* as a PDF (kept as-is after physical delivery/
signature; the xlsx often just isn't retained). Genuine PDF-only QTN/INV
files turned out to be rare/noisy by comparison, so this stays DO-only
for now — the same door is open to extend later if needed.

- **`engine.read_do_pdf(path)`** (new): opens the PDF with PyMuPDF
  (lazy `import fitz`, same pattern as `extract_product_options`/
  `to_png_pages`), concatenates every page's text, and:
  - Reads the header via a new generic `_read_pdf_label_block(lines,
    label_keys, stop_at)` — matches "Label" lines (colon optional —
    real templates are inconsistent: some say "Rev:", others just
    "Rev") and takes every following non-empty line up to the next
    known label as the value, joined with a space. That multi-line
    join mattered in practice: one real DO's Project value line-wraps
    across 3 lines ("LA ROSA 03 & " / "04 / VILLA " / "NOVA") — an
    earlier version that only grabbed exactly 1 line after the label
    truncated it to "LA ROSA 03 &". A label whose next line is itself
    another label (or the stop marker) means that field was genuinely
    left blank on the original — correctly omitted rather than
    swallowing the next label's text.
  - Splits items by locating sequential bare-integer lines (`1`, `2`,
    `3`, …) as row starts — the same "detect the row number sequence"
    trick used nowhere else in this codebase yet, chosen because a
    PDF's linear text extraction has no cell/table structure to key
    off like the xlsx readers do. Everything between one row-number
    line and the next belongs to that item; the *last* line inside a
    row matching `<number><unit>` (e.g. "3 ROLLS", "5PCS" — spacing
    varies) is the qty+unit, everything before it is the description.
  - **Real gotcha, caught by testing a 2-page DO**: the printed
    "DELIVERY ORDER" title + company letterhead block repeats after
    the item table on *every* page (a layout artifact, not a true
    end-of-list marker) — an earlier version treated it as a stop
    marker and silently dropped every item after page 1. Fixed by only
    stopping at "Delivered By:", which really does appear exactly once
    on the true last page.
  - Returns `{}` (no text layer at all) for a scanned/signed PDF —
    there's no OCR here, same "best-effort, never guess" rule as
    everywhere else; the route below turns that into a plain-language
    error rather than silently showing an empty form.
- **`app.py`'s `_api_doc_from_pdf(rel, path, meta)`** (new): gated to
  `doc_type == "DO"` (via `parse_filename` or the same
  `engine._guess_type` keyword guesser `scan_all` uses) — anything else
  returns a 400 telling the user only DOs support this. A 422 with a
  human-readable message covers the no-text-layer case. On success,
  `imported: true` always (never overwrites the original PDF; Generate
  saves a brand-new DO xlsx+pdf in the app's own template, same as
  every other best-effort import in this app).
- **`/api/doc`** now branches on the request's own extension
  (`ext in (".xlsx", ".pdf")`) rather than requiring `.xlsx`.
- **All Docs row rendering**: `isDoPdf = !hasXlsx && hasPdf &&
  r.type==='DO'` — when true, the "Open in CS" button calls `openDoc(pdfRel)`
  (the same function used for xlsx editing) instead of falling back to
  `openCS(rel)` (the old read-only thumbnail, still used for every other
  PDF-only case).
- Verified against several real DO PDFs (read-only, no Generate/Save
  against F:\ data): a single-page one, a two-page one (confirmed all
  11 items across both pages after the trailer fix, not just page 1's
  7), one with genuinely blank Project/LPO fields (correctly left
  blank, not guessed), and one scanned/signed copy (correctly rejected
  with the "no selectable text" message rather than showing a blank
  form). Also confirmed a DO that has *both* a `.pdf` and an `.xlsx` for
  the same stem still goes through the existing xlsx path (higher
  fidelity, since xlsx cell layout is more reliable than PDF text
  extraction) — the PDF path only ever engages when there's truly no
  xlsx twin.

## Adaptive xlsx header/customer reading + real Attn/Address/PO Box/City/Country for QTN/INV/DO

Follow-up complaint against the real INV-10188 file: opening it for edit
showed INV Number/Date/Company but left QTN Number, LPO Number, and the
entire customer/company block blank — even though the real xlsx plainly
has all of that. Ask was explicit: make the reader adapt to whatever
layout a document actually uses, and give QTN/INV/DO real editable
company-detail fields (not just read-only).

- **Two real storage mechanisms discovered by unzipping actual files**:
  (1) some legacy files share the app's own cell layout almost exactly
  (just a different filename convention) — e.g. INV-10188's "QTN
  Number"/"LPO Number" labels sit at the *exact* cells (`I5`/`I6`) the
  app's own `HEADER_CELLS` already expects; (2) the "To" customer block in
  many real files isn't a cell at all — it's a floating Excel **shape**
  (a drawn textbox), invisible to `openpyxl`'s normal `ws.cell()` API,
  confirmed by unzipping a real file and finding the customer's name/
  address/TRN in `xl/drawings/drawing1.xml`, not any cell. Both needed
  their own reader.
- **`engine.read_xlsx_header_labels(ws, label_keys, max_row=40)`** (new):
  scans every cell in the top ~40 rows for text matching a known label
  (colon optional — `_norm_pdf_label`, shared with the PDF DO reader,
  handles "Rev:" vs "Rev"), takes the next non-empty cell to the right
  (skipping past it if that cell is itself another label — the field was
  left blank) or the cell below as the value. `_XLSX_HEADER_LABELS` gives
  per-type label→field maps (QTN/INV/DO each have their own set of
  recognized labels). This is the exact same "find the label, take what's
  next to it" idea as `_read_pdf_label_block`, just against a cell grid
  instead of PDF text lines — proven correct by the fact it works whether
  or not the file happens to share the app's own cell positions.
- **`engine.read_xlsx_customer_shape(path)`** (new): unzips the xlsx,
  parses every `xl/drawings/drawingN.xml` for shape anchors + text,
  finds a shape whose own text is just a "To"/"Bill To"/"Customer"/
  "Client" label, then returns the text of the nearest shape at or after
  it (same column range, same row or below) — the customer block is
  almost always the very next shape geometrically, per every real sample
  checked. Returns `""` (not a guess) if no label shape is found.
- **`/api/doc`'s best-effort branch** now merges both: `qtn_number`,
  `lpo_number`, `type`, `area`, `rev` come from the generic label scan;
  `customer_block` tries the shape scan first, falling back to the plain
  `CUSTOMER_CELL` cell value for files that do use a real cell. The
  **editable** (filename-matched) path gets the same `customer_block`
  treatment inside `read_full_record`, so reopening an app-generated file
  shows its customer block too.
- **Real editable Attn/Address/PO Box/City/Country for QTN/INV/DO**: the
  `#qtn2-extra` block (previously hidden for every type except QTN2) is
  now always shown — `setType()` no longer toggles it by doc type. The
  same richbox `#customer_attn`/`#customer_address` elements are reused
  for every type (a richbox is just a styled contenteditable div; xlsx
  types simply read `.textContent` off it instead of the HTML QTN2 needs
  for its own template), so no elements were duplicated.
- **`customerBlockForXlsx()`** (new): QTN/INV/DO's bundled xlsx templates
  only have *one* free-text "To" cell (confirmed by inspecting them —
  `C3` for QTN/INV, `F3` for DO — no separate name/address/PO-box
  fields the way QTN2's own HTML template has), so Company + Attn +
  Address + "PO Box X, City, Country" all compose into one plain-text
  (no HTML — `collectQtn2Extra()`/`composedCustomerAddress()` stay
  HTML-based and untouched, only used for QTN2) multi-line block, sent as
  `customer_block` in `collectDocData()`/`runPreview()`'s payload
  whenever `TYPE!=='QTN2'`.
- **`engine._write_customer_block(ws, doc_type, text)`** (new, called
  from `fill_quotation`/`fill_invoice`/`fill_delivery_order`): writes
  into `CUSTOMER_CELL[doc_type]` with `wrap_text=True` — **without it the
  cell's existing center alignment clips a multi-line block equally from
  both ends** (caught by rendering a test file: "TEST CUSTOMER CO
  LLC..." came out as "CO LLCAttn: Mr. Test PersonAl Quoz Industrial
  Area 1PO Box 12345, Dubai, Un" — truncated on *both* sides, no
  linebreaks). Skips writing entirely when blank, so an empty field
  doesn't blank out the template's own border/placeholder design.
- **The merged "To" cell is only 3 rows tall by default and doesn't
  auto-grow** — a real 7-line customer block (name + 2-line address +
  contact person + phone + TRN, typical for this business's real
  documents) got clipped after ~4 lines even with `wrap_text` on, since
  Excel/LibreOffice don't expand a merged cell's row height to fit
  content. Fixed by measuring the block's line count after writing and,
  if it exceeds what the merge's current row heights can hold, growing
  each spanned row's height proportionally (`ws.row_dimensions[r].height`)
  — confirmed by re-rendering the same 7-line test block and seeing every
  line fit with no clipping.
- **Round-trip de-duplication**: since `customerBlockForXlsx()` always
  puts the company name first, reopening an app-generated file (via
  `openDoc()` or `loadDraft()`) strips the block's first line back off
  when it exactly matches the Company field — otherwise re-Generating
  would duplicate the company name a little further down the Address box
  every time the doc gets reopened and resaved. A legacy file's own first
  line essentially never matches the (usually shorter, folder-derived)
  company name exactly, so real historical content is left untouched.
  Attn/PO Box/City/Country are never guessed apart from the recovered
  blob — there's no reliable way to tell which line is which — so on
  reopen the whole thing lands in Address and Attn/PO Box/City/Country
  stay blank for the user to redistribute if they want to.
- `fillFromClientIfBlank`/`applyClientPick`/`saveCurrentAsClient` had
  their `TYPE==='QTN2'`-only guards removed, since the fields they touch
  are now visible (and meaningful) for every type.
- Verified against the real INV-10188 file (read-only, no Generate/Save
  against F:\ data): QTN Number (30227) and LPO Number
  (LTTR-PO-00241-1), previously blank, now populate; the full 7-line
  customer block (LTS TRADING LLC's name/address/contact/TRN) appears in
  Address; opening a fresh new Tax Invoice shows the same fields empty
  and ready to type into, with the live preview correctly composing them
  into the To box; confirmed QTN2 is completely unaffected (still its
  own richbox/HTML path, `#qtn2-extra` still visible, no console errors).
  Generation itself was verified only via standalone scratch-directory
  scripts calling `engine.fill_invoice` directly (never through the
  running app's Generate button, and never against a real F:\ folder),
  per the standing rule against exercising Generate/Save on production
  data.

## Two-step confirmation before overwriting an existing document

Requested directly: editing a previously-created document should carry a
persistent warning, and saving should require reviewing a change summary
plus a separate red "are you sure" step before anything actually gets
written — `window.confirm()`/`alert()`-style native dialogs aren't enough
here (and `confirm()`/`prompt()` are already documented elsewhere in this
file as silent no-ops in this environment anyway), so this is custom UI.

- **`.editwarnbanner`**: a persistent amber strip under the edit modal's
  bar, always visible for the lifetime of the modal (not a toast that
  fades) — "You're editing a document that was already created…".
- **`EDIT_SNAPSHOT`**: a deep clone (`JSON.parse(JSON.stringify(...))`)
  of `collectDocData()`, taken at the end of `enterDocEditMode()` once
  every field has been populated. **Must be a deep clone, not just a
  fresh object** — `collectDocData()`'s `items` array is `items.filter(...)`,
  which returns a new array but the *same item objects* `upd(i,k,v){items[i][k]=v}`
  mutates in place; a shallow snapshot would silently drift to match
  every edit as it happened, making the diff always show "no changes."
  Confirmed this would have been a real bug by checking `EDIT_SNAPSHOT`
  after mutating a live item — the clone stayed at its original value.
- **`onGenerateClick()`**: the Generate button's new entry point —
  `requestSave()` (the two-step flow) when `EDIT_MODE` is true, otherwise
  the existing plain `generate()` for brand-new documents, which need
  none of this ceremony.
- **`diffDocData(orig, cur)`**: field-by-field comparison against a fixed
  set of header keys (number/date/project/qtn_number/lpo_number/etc,
  company, customer_block) plus discount/vat and a per-index item
  comparison (`JSON.stringify` equality — good enough for "did this
  change," not trying to describe *how*). Returns human-readable strings
  like `Company: "LTS" → "LTS Trading"` or `Item 2 changed`.
- **Step 1** (`requestSave()`): validates company/number are filled (same
  checks `generate()` itself does, just fired earlier so the confirmation
  dialog doesn't open on an invalid form), then shows the diff in
  `#saveconfirmmodal` with a plain "Continue to Save" button.
- **Step 2** (`showSaveConfirmStep2()`): swaps the same modal's content to
  bold red (`#b91c28`) warning text and a red "Yes, Save" button next to
  Cancel. The wording is conditional on `EDITING`: a true overwrite
  ("cannot be undone") vs. an imported best-effort doc, which actually
  saves as a *new* file ("the original file's layout doesn't match the
  app's own template, so it won't be modified") — the two cases have
  genuinely different consequences and shouldn't share one warning.
  `confirmAndGenerate()` only calls the real `generate()` after this step.
- **Real bug caught while verifying**: `#saveconfirmmodal` reuses
  `.clientmodal`'s styling, which was `z-index:210` — one *lower* than
  `.editmodal`'s `220`. Since this dialog only ever opens from inside the
  edit modal, it was rendering completely hidden behind it (confirmed via
  `classList.contains('hide')` returning `false` — i.e. genuinely "shown,"
  just stacked underneath). Fixed by bumping `.clientmodal` to `225` —
  which incidentally also fixes the *same* pre-existing bug for the
  Product Builder and Client editor modals, both `.clientmodal` too and
  both reachable from inside the edit modal's line-items card, that
  nobody had noticed yet.
- Verified against the real INV-10188 file (read-only up to the final
  step — no Generate/Save run against F:\ data, per the standing rule):
  opened it, changed a line item's price, clicked Generate → "Review
  changes" modal correctly showed "Item 1 changed" only; clicked
  "Continue to Save" → red confirmation correctly explained this
  particular file saves as a new document (not an overwrite), since it's
  a best-effort import; clicked **Cancel** (not "Yes, Save") to stop
  short of touching the real file, confirmed via the network log that no
  `/api/generate` request was ever sent.

## Submissions: QTN → LPO → DO → scanned DO → INV, bundled and tracked

New top-level feature per the user's own description of their real
workflow: a confirmed Quotation gets an LPO from the customer; the
LPO-confirmed quantities immediately produce a real Delivery Order; once
the material is delivered and the signed DO is scanned back in, the
system links it and generates the Invoice from those same quantities —
Quotation, LPO, DO, and Invoice end up tracked together as one record.
Scoped via upfront clarifying questions rather than guessed: LPO is a
real uploaded file (no OCR — LPO layouts vary too much per client to
parse reliably, same reasoning as everywhere else in this app); matching
is a human reviewing/adjusting per-item quantities, not an automatic
hard block; the DO generates for real immediately, not as a draft; and
linking the scanned DO is a manual file pick from a **dedicated new
Settings folder** for scanned DOs (the user's own answer — not reusing
`do_folder`, since in practice the scanned copies land somewhere else
before being filed).

- **New setting**: `scanned_do_folder`, same pattern as every other
  document folder setting (`SETTINGS_FIELDS`, Settings UI card, native
  folder-choose dialog via the existing `/api/browse`).
- **`submissions/<BRAND>.json`** (new, mirrors `drafts/<BRAND>.json`'s
  storage pattern): one record per submission — `qtn_rel`/`qtn_number`,
  `company`/`project`, `items` (each with its own `lpo_qty`, the
  LPO-confirmed quantity, alongside the quotation's original `qty`),
  `lpo_number`/`lpo_filename`/`lpo_saved_name`, `do_number`/`do_rel`,
  `scanned_do_rel`, `inv_number`/`inv_rel`, and `stage` (`do_generated` →
  `delivered` → `invoiced`). The uploaded LPO file itself is **not**
  base64-stored in the JSON (would bloat it for a multi-page PDF) — it's
  saved to disk at `submissions/<BRAND>/<id>/lpo.<ext>` and only the
  filename is referenced, same "real files, not blobs in JSON" instinct
  as every other document folder in this app.
- **`POST /api/submissions`**: creates the record **and** immediately
  generates a real DO via `engine.generate("DO", ...)` — the same
  function the normal Build/Generate flow uses — with `lpo_qty` (not the
  quotation's original `qty`) as the DO's quantity, so a partial
  delivery is reflected correctly from the start. Numbering reuses
  `_next_number_for()`, a small refactor pulled out of the existing
  `/api/next-number` route so both share one implementation.
- **`POST /api/submissions-generate-invoice`**: generates the Invoice
  from the **same** `lpo_qty` values used for the DO (not the
  quotation's original quantities) — DO and INV always agree on what was
  actually ordered/delivered because they're both built from the one
  shared items list on the submission record, never re-derived from
  re-reading either generated file.
- **`POST /api/browse-scanned-do`**: a native file-*open* dialog (not the
  existing `/api/browse`, which only does folders or the one special
  save-as case for `clients_file`) rooted at `scanned_do_folder` via
  `initialdir`. Returns a path relative to that folder when the pick is
  inside it, or falls back to an absolute path if the user browses
  elsewhere — `_resolve_scanned_do()` handles either form when opening it
  back.
- **`/api/doc` extended to read QTN2 sidecars**: the Submissions picker
  needs a confirmed quotation's items regardless of whether it's a
  legacy xlsx or a `QTN2` PDF — `_api_doc_from_pdf()` gained a `QTN2`
  branch that just returns `engine.read_sidecar(path)` (the exact
  generation payload already saved next to every QTN2 PDF) rather than
  re-parsing anything, since QTN2 never needed round-trip reading before
  this.
- **Real bug caught while testing**: a JS string had `customer\\'s`
  (double backslash) instead of `customer\'s` (single) — the extra
  backslash closed the string early, breaking every function
  declaration after it in the whole script (`typeof view` came back
  `"undefined"` — the entire inline script had failed to parse, not just
  one function). Traced by extracting the served page's inline
  `<script>` block and confirming the exact malformed sequence in the
  file, since the browser console gave no error at all (a hard parse
  failure before any code runs doesn't always surface as a catchable
  runtime error the console-log tool can see). Fixed both occurrences.
  Lesson: when hand-writing JS string literals with an apostrophe inside
  single-quoted strings, it's `\'` (one backslash) — `\\'` is an escaped
  backslash *followed by* a real, string-ending quote.
- **Real UI-chrome bug caught while testing**: `#saveconfirmmodal` (see
  the two-step confirmation section above) reusing `.clientmodal`
  surfaced that its `z-index:210` sat *below* `.editmodal`'s `220` —
  fixed there already by bumping `.clientmodal` to `225`, which this
  feature's own confirmation dialogs (and the QTN-picker/item-confirm
  modal, also `.clientmodal`) benefit from too.
- The "Import Scanned DO" native file dialog can't be driven by browser
  automation (it's an OS-level window, not part of the page) — verified
  its backend (`/api/submissions-link-scanned-do`) directly instead by
  placing a dummy file in a scratch "scanned DOs" folder and calling the
  endpoint with its relative path, then confirming the UI picked up the
  `delivered` stage correctly after a refresh.
- **Verified fully end-to-end using a temporary settings swap to scratch
  folders** (per the standing rule against exercising Generate/Save on
  real F:\ data): backed up `config.json`, pointed `do_folder`/
  `inv_folder`/`scanned_do_folder` at throwaway scratch directories,
  ran the complete flow through the real running app — picked a real
  quotation (LTS QTN 30268, read-only search against real data), 
  confirmed an LPO quantity, created the submission (a real DO
  generated into the scratch folder, confirmed on disk), linked a dummy
  scanned DO, generated the Invoice (confirmed on disk in the scratch
  INV folder), deleted the test submission, then restored the original
  `config.json` and confirmed via `/api/settings` that the real F:\
  paths were back before continuing. No real document folder was ever
  written to.

## Fixed: stray "Could not render a preview." text under a perfectly good preview

User-reported, with a screenshot circling the text sitting in the empty
canvas below an otherwise correctly-rendered single-page preview. The
string only exists in one place — `setPreviewImage()`'s `img.onerror`
handler — but that function is only called from `generate()`/`openDoc()`,
neither of which had run in the reported scenario (a brand-new,
never-generated Quotation). Root cause: `img.onload`/`img.onerror` are
assigned directly onto the `#previewimg` element and **persist across
calls** — if an earlier `setPreviewImage()` call's image request is slow
or fails, and a *newer* `showPreviewPages()` call renders the correct
multi-page preview before that old request resolves, the stale
`onerror` still fires when it eventually does, unhiding `#previewempty`
with the error text *underneath* the now-correctly-showing
`#previewpages` — both simply stack in normal document flow since
neither is absolutely positioned over the other.

Fixed with a monotonic `previewImgToken`: `setPreviewImage()` captures
the token at call time and its `onload`/`onerror` callbacks bail out
immediately if the token has since changed; `showPreviewPages()` bumps
the token too, so it invalidates any in-flight `setPreviewImage()`
request the moment a newer preview supersedes it. Verified by
deliberately reproducing the race — called `setPreviewImage()` with a
URL guaranteed to 404, immediately followed by `showPreviewPages(1)`,
then waited for the failed request to resolve — confirmed
`#previewempty` stayed hidden with its default text and `#previewpages`
stayed visible, where before the fix this exact sequence would have
surfaced the bug.

## Submissions rework: auto-triggered from Quotation approval, DO+INV together upfront

Follow-up request: automate the Submissions pipeline built earlier rather
than requiring a manual "+ New Submission" pick every time. Scoped via
clarifying questions before touching anything, since this genuinely
changed the sequencing of what was already built: LPO moves to the *end*
of the flow instead of the start; the DO and Invoice generate together,
immediately, from the quoted (not LPO-confirmed) quantities; "in progress"
is a real, visible state (red in All Docs) rather than an internal-only
notion; and "build the submittal" produces an actual merged PDF, not just
a status flip.

- **New stage sequence**: `in_progress` (QTN Approved → DO + INV both
  generated for real, right away, from the quotation's own quantities) →
  `delivered` (scanned DO linked — the "delivery confirmed" moment) →
  `submittal_built` (LPO attached, quantities reconciled, one merged PDF
  produced). Replaces the old `do_generated`/`delivered`/`invoiced`
  sequence from the first pass — LPO no longer gates DO creation at all.
- **Mandatory status gate**: `onGenerateClick()` now routes QTN2 through
  `openStatusGate()` before ever calling `generate()` — a modal listing
  all five statuses with descriptions, defaulting to nothing pre-selected
  as "confirmed" (every click is an explicit choice, not a passive
  acceptance of whatever the segmented control already showed). Picking
  **Approved** shows a second prompt — "generate the DO and Invoice now
  too?" — before proceeding; any other status just generates normally.
  `generate()` was changed to actually `return` its result (previously a
  fire-and-forget side-effecting function) so the Approved-flow can read
  back the just-generated PDF's filename and reuse it as `qtn_rel`.
- **`_generate_do_and_inv()`** (new, in `app.py`): the shared core both
  the automatic (post-Approval) and manual ("+ New Submission") paths
  call — generates DO and INV **together**, from one shared items list,
  optionally with explicit `do_number`/`inv_number` passed in so a later
  correction overwrites the same files instead of minting new ones.
- **All Docs red highlight**: `/api/index` cross-references
  `load_submissions()` — any DO/INV belonging to a submission that
  hasn't reached `submittal_built` gets `in_progress: true`, matched by
  **`(type, number)`, not file path** (numbers are the stable identifier;
  paths can be stored differently depending on how a record was reached).
  **Real bug caught here**: the first version compared submission numbers
  (plain ints, e.g. `1`) against All Docs' filename-derived numbers
  (zero-padded strings, e.g. `"0001"`) as raw strings — `"1" != "0001"`
  never matches, silently no rows ever highlighted. Fixed by comparing
  numerically (`int(num)`) on both sides. `.row.inprogress` gets a red
  tint/border and an "In Progress" pill in the row.
- **`engine.build_submittal_pdf(parts, out_path)`** (new): merges the
  Quotation + LPO + scanned DO + Invoice — any mix of PDF and image
  (jpg/png) — into one PDF via PyMuPDF. Verified directly first that
  `fitz.Document.insert_pdf()` flatly refuses a non-PDF source
  ("source or target not a PDF") before writing the real function, so an
  image part gets its own new page sized to the image instead of being
  inserted as pages. Skips any part that's missing, unreadable, or not a
  real file (confirmed in testing: a dummy scanned "DO" that was actually
  a plain text file with a `.pdf` extension was silently skipped rather
  than failing the whole merge) — a submittal built from 2 of 4 real
  parts is still useful.
- **`/api/submissions-build-submittal`** (new, replaces the old
  `-generate-invoice` route): this is where the LPO shows up for the
  first time. If the confirmed delivered quantities differ from what was
  quoted, it calls `_generate_do_and_inv()` again with the *same*
  `do_number`/`inv_number` — overwriting the existing files in place —
  before merging. `_resolve_qtn_pdf()` handles getting a PDF for the
  Quotation regardless of whether it's a legacy xlsx (uses its `.pdf`
  sibling, or converts on the fly) or already a QTN2 PDF.
- **Real reliability bug caught while testing `_generate_do_and_inv()`**:
  generating DO then INV back-to-back triggered a genuine LibreOffice
  headless conversion failure — `soffice.exe` exited non-zero with no
  useful stderr. Retrying the *exact same* conversion by hand a few
  seconds later succeeded immediately, confirming it's LibreOffice's
  per-profile lock still being held from the first conversion, not a bad
  file. `engine.to_pdf()` now retries once after a 2-second delay before
  raising — a small, targeted resilience fix directly motivated by a
  failure this feature's own back-to-back-generation pattern made far
  more likely to hit than before.
- Manual "+ New Submission" flow simplified to match: step 2 just shows
  the quoted items read-only and generates DO+Invoice immediately (no
  LPO fields anymore — moved entirely to the Build Submittal step).
- Verified the complete chain against real data end-to-end (temporary
  settings swap to scratch `qtn2_folder`/`do_folder`/`inv_folder`/
  `scanned_do_folder`, config backed up and restored after, per the
  standing rule): created a real Quotation → mandatory status modal →
  Approved → confirmation prompt → DO 1 + INV 1 generated for real and
  confirmed red/"In Progress" in All Docs → linked a scanned DO → Build
  Submittal modal → merged `submittal.pdf` confirmed on disk with the
  expected page count → stage correctly reached `submittal_built` →
  deleted the test submission and restored the original folder settings.

## Nav reorder, colorized QTN2 status everywhere except the document, Terms & Conditions builder

Three smaller, independent requests handled together:

- **Nav reorder**: `#n-clients` moved to sit directly above `#n-settings`,
  below the `flex:1` spacer — was previously between All Docs and
  Submissions. Pure markup reorder, no JS/logic change.
- **Colorized QTN2 status, everywhere except the printed PDF**: the user
  was explicit that colorizing is welcome throughout the app UI but must
  **not** touch the document itself. `templates_html/quotation.html`'s
  own status pill was already a single neutral navy-outline style
  regardless of status value — confirmed unchanged, left exactly as is.
  Added a shared color scheme (Draft=gray, Sent=blue, Approved=green,
  Revised=amber — "None" renders no badge at all, since it means no
  status tracking) applied in three places:
  - **All Docs**: `/api/index` now reads `status` out of the QTN2
    sidecar (same `read_sidecar()` already used for attn/address) and
    attaches it to the record; `renderList()` renders a `.statuspill`
    next to the row.
  - **Build tab's own status segmented control** (`#qtn2-statusseg-top`):
    the *active* button now takes its category color instead of the
    generic dark highlight — `#qtn2-statusseg-top button.on[data-s=X]`
    attribute-selector rules, no JS change needed since `data-s` was
    already on each button.
  - **The mandatory status-confirm modal** (see the two-step-confirmation
    section above): each option button gets a `border-left` accent in
    its category color via a new `STATUS_COLOR` JS map.
- **Terms & Conditions builder** (QTN2 only — `html_engine.py` already
  accepted a `data.terms{delivery,payment,warranty}` dict with sensible
  defaults; this just adds the UI to actually set it instead of always
  falling back to the hardcoded defaults):
  - **Delivery**: a preset dropdown (the user's own "ranged table" —
    1-2/2-4/4-6/6-8/8-10/10-12 weeks, **10-12 standard/default**) with
    the same "Custom…" escape-hatch pattern used elsewhere (Unit, Product
    Builder dropdowns) for anything outside the presets.
  - **Payment**: a variable list of `{percent, label}` stages (2 by
    default — Advance/Upon Delivery, matching the prior hardcoded
    standard — add/remove for e.g. a 3-stage Advance/Interim/Final
    split), composed into `"50% Advance, 50% Upon Delivery"` on the fly.
  - **Warranty**: single-select segmented control among 3/5/7/10 years
    (5 is standard/default), despite being described as "checkboxes" in
    the request — a quotation can only carry one warranty duration at a
    time, so a radio-style single-select is what "standard box plus
    additional boxes" actually means functionally.
  - **`collectQtn2Extra()`** now also returns `terms` (the composed
    strings `html_engine.py` expects) and `terms_ui` (the raw
    delivery/payment-array/warranty state) — deliberately two different
    shapes, since round-tripping the *composed* string back into
    structured rows on draft-reload would be lossy guessing, while
    `terms_ui` lets `loadDraft()` restore the exact editable state
    without re-parsing anything.
  - `resetTerms()` (delivery back to 10-12 weeks, payment back to the
    2-stage standard, warranty back to 5 years) wired into `setType()`'s
    reset branch and the initial page-load `setType('QTN2')` call, so a
    fresh document always starts from the standard terms.
- Verified live: nav order correct; generating a Quotation with status
  set to Draft/Sent/Approved/Revised each showed the matching color on
  the Build tab's own segmented control and (via a scratch-folder test,
  config backed up and restored after) the correct colored pill in All
  Docs — confirmed "Approved" rendered green with no red "In Progress"
  pill when auto-DO/INV generation was declined; changed Delivery to
  "2-4 weeks" and Warranty to 10 years and confirmed the live PDF preview
  updated its Terms & Conditions block to match, while the status pill
  printed on the document itself stayed its original plain, uncolored
  style throughout.

## Fixed: New Submission showed blank company and blank quantities for legacy QTNs

User-reported via a screenshot: "New Submission — " with nothing after
the dash, and every item showing "Qty" with no number. Both traced back
to the same best-effort xlsx-reading path used when a quotation's
filename doesn't match this app's own convention (the common case for
real historical files) — and both were real, non-cosmetic bugs, not
just missing niceties.

- **Blank quantities**: `engine.read_items_from_doc()` — the best-effort
  line-item reader — only ever extracted `description` (plus a photo if
  present), never `unit`/`qty`/`price`, regardless of layout. Confirmed
  by inspecting the exact file from the report: it turned out to use
  this app's own precise column labels (`No/Type/Photo/Item Description/
  Unit/Qty/Price/Vat 5%/Amount` in the header row) despite not matching
  the filename convention — the data was sitting right there, just never
  read. Fixed by having the function scan that same header row (already
  located to find the description column) for cells labeled Unit/Qty/
  Price/Type — a few label variants each, case-insensitive — and reading
  those columns per item row too. Each column is independently optional,
  so a layout missing one still gets whatever it does have.
- **Blank company**: worse than just missing — the *existing* fallback
  (top-level folder name) was actively wrong for a large share of real
  files. Checked 15 real quotations directly: files sitting in the
  folder root had no folder name to fall back to at all (blank), and
  files organized under a folder like `"ABU DHABI QTN"` or
  `"ADS QUOTATION"` inherited that as their "company" — but those are
  **region/category buckets holding many different clients' files**, not
  a client name at all. Fixed by preferring the customer block's own
  first line (the real company name, already being read via
  `read_xlsx_customer_shape()`/the cell fallback for the `customer_block`
  field) as the primary source, falling back to the folder name only
  when no customer block could be found at all. This also happens to
  make `openDoc()`'s existing first-line-dedup logic (documented
  earlier: strip the block's first line from Address when it matches
  Company, so re-Generating doesn't duplicate it) *more* correct than
  before, not less — now that Company is genuinely derived from that
  same first line, the two always agree.
- Verified against the exact file from the report
  (`ARTEMIS_ QTN-30265_LTS_J2 VILLA_DECORATIVE_05.08.2025_rev1.xlsx`,
  read-only): `/api/doc` now returns `company: "LTS TRADING LLC"`
  (previously `"LTS QTN"`, the enclosing folder, not the real client)
  and both items carry their real `qty`/`unit`/`price`; reproduced the
  same result live through the actual New Submission picker — title
  correctly reads "New Submission — LTS TRADING LLC" and both items show
  "Qty 1" instead of blank.

## Statement of Account — income, outstanding balances, a chart

New top-level feature. Scoped via clarifying questions first, since the
central design question — how to handle payment history for thousands of
real historical invoices with zero payment records — determines whether
the feature is trustworthy on day one or not: manual Paid/Unpaid toggle
per invoice (no bank integration exists to do this automatically), and
**only track from today forward** — historical invoices are excluded
from the whole feature entirely rather than defaulting to "unpaid" (which
would make the outstanding balance look enormous and almost entirely
wrong, since most old invoices were presumably already settled).

- **`finance/<BRAND>.json`** (new, mirrors `drafts/`/`submissions/`'s
  per-brand JSON pattern): one entry per Invoice generated from today
  onward — `rel`, `number`, `company`, `date`, `subtotal`/`vat`/
  `discount`/`total`, `paid`, `paid_date`. Nothing here is backfilled
  from the historical archive; the ledger starts empty and only grows as
  new Invoices are generated.
- **`record_invoice_in_ledger(data, xlsx_path, brand, inv_folder)`**:
  computes totals directly in Python from the same items/discount/vat
  the invoice was just filled with, via `html_engine.compute_totals()` —
  the exact same function QTN2 already uses for its own printed totals,
  now shared rather than duplicated. Deliberately does **not** read the
  total back out of the xlsx's formula cells — confirmed by checking a
  real historical invoice that those DO carry cached values (Excel
  computes and saves them whenever a human opens the file), but a
  brand-new file this app just wrote via openpyxl has never been opened
  by anything that computes formulas, so its cached values would still
  be blank. Called from both `/api/generate` (the normal Build/Generate
  flow, gated to `dtype=="INV"`) and `_generate_do_and_inv()` (the
  Submissions auto-generation) — every real path that produces a real
  Invoice feeds the same ledger.
- **Editing an existing invoice and renaming it** (different number/
  company/date changes the filename) drops the stale ledger entry for
  the old, now-deleted file rather than leaving an orphan pointing at
  nothing — handled right where `/api/generate`'s existing `replace`
  logic already deletes the old xlsx/pdf.
- **`GET /api/finance/ledger`** / **`POST /api/finance/mark-paid`**:
  the only two routes needed — aggregation (by month, by company) happens
  client-side over the raw ledger, since it's small and grows slowly.
- **Chart**: hand-rolled inline SVG (no charting library, consistent
  with the rest of this app), built per the dataviz skill's procedure —
  grouped bars (Invoiced/Collected) by month, legend, gridlines, a hover
  tooltip, direct `data-tip` labels. Colors reuse the status-color pair
  already established elsewhere this session (blue=Sent/informational,
  green=Approved/good) rather than inventing a new palette. Skill also
  calls for running `scripts/validate_palette.js` on any chart palette —
  **couldn't**, no Node.js in this environment (confirmed:
  `node --check`/`node --version` both fail) — so this pair is a
  judgment call, not a validated one; compensated with secondary
  encoding (legend, direct tooltip labels, fixed left/right bar position
  per series) so identity was never color-alone regardless.
  - **Real bug caught while verifying**: the gridline builder wrote
    `stroke-width=1/>` (no space before the self-closing slash). Because
    unquoted HTML attribute values can legally contain `/`, the browser
    parsed that as `stroke-width="1/"` with **no actual close** — every
    `<line>` stayed open, silently swallowing all the `<rect>` bars and
    subsequent `<line>`s as its own (invalid) children, none of which
    render inside an SVG `<line>`. The chart looked completely empty
    (just the legend) with zero console errors, since this is valid-
    enough markup to parse without throwing — only caught by inspecting
    the actual rendered DOM (`outerHTML`) and noticing five stray
    `</line>` closing tags bunched at the very end, all nested inside
    each other. Fixed by quoting the value and spacing the slash
    (`stroke-width="1" />`). Lesson: self-closing SVG tags built via
    string concatenation need a space before `/>`, or an unquoted
    numeric attribute right before it will absorb the slash.
- Verified end-to-end in a scratch `inv_folder` (config backed up and
  restored after, per the standing rule): generated two real test
  invoices for two different companies, confirmed both landed in the
  ledger with correct computed totals (1000 + 5% VAT = 1050 each);
  opened Statement of Account and confirmed the KPI tiles, chart, and
  company table all matched; toggled one invoice to Paid and confirmed
  Collected/Outstanding updated live, the chart grew a green bar, and the
  company table re-sorted by remaining balance — then cleared the test
  ledger entries and restored the original settings.

## Fixed: edit-mode popups opened behind the editor; Tax Invoice VAT lost on edit

Two bugs that made "Edit" from All Docs look broken:

- **Popups opened behind `#editmodal`.** The full-window editor sits at
  `z-index:220`, but the shared floating popovers it uses were all below
  it: the rich-text toolbar (Bold/Italic/Underline/Strike/Color), the
  Company/Attn/Project autocomplete, the Client picker, Product Finder,
  Drafts picker and the other `.clientpicker` popovers (190), the file
  menu (180), the read-only `#csmodal` datasheet preview (200), and the
  toast (no z-index at all). Every one of them "opened" but was hidden,
  so in the editor those tools did nothing visible. They now sit at 240
  (`#csmodal` at 228, toast at 700). Rule of thumb: any new floating
  popover must stack above `.editmodal` (220) and the `.clientmodal`
  dialogs (225), or it will silently vanish in edit mode.
- **Tax Invoice VAT/discount dropped on edit.** `engine.read_full_record()`
  never read the summary block back, so `/api/doc` returned no
  `vat`/`discount` and `restoreDiscVat()` defaulted VAT to off. Any edit
  re-rendered and saved the invoice without VAT. Added
  `engine.read_summary_block()`, which parses the formulas
  `_write_summary_block()` writes (`=J19*(5/100)`, `=MAX(J19-x,0)`,
  `=x`) back into `{discount, vat}`.

## Datasheets: "Fit to one page" (per-datasheet checkbox)

- Basics section of the Sololuce Datasheet form has a **Fit to one page**
  checkbox (`#cat-fit-one-page`, saved as `fit_one_page`). Off by default,
  so every existing datasheet renders byte-for-byte as before.
- When on and the PDF would run to 2+ pages,
  `html_engine._fit_datasheet_to_one_page` re-renders with CSS `zoom`
  (`fit_zoom` in `sololuce_datasheet.html`) on the two body blocks only
  (two-column section + Ordering Table) and binary-searches the largest
  zoom (0.70–1.00, 0.01 steps) that still prints as one page. Header and
  footer are never scaled. A datasheet that already fits costs no extra
  render; one that can't fit even at 0.70 keeps its normal multi-page output.
- Pagination is decided only by Chromium's print pass, so the search counts
  real PDF pages (PyMuPDF) rather than predicting from the DOM.
- **Footer gap (separate from Fit to one page):** `sololuce_datasheet.html`
  sets `<doc-page footer-gap="0.55pt">`. That's a new opt-in `doc-page.js`
  attribute for the space reserved above the footer's measured height (it
  defaults to the page margin, so every other doc type is unchanged). Before
  this, datasheets left a ~1.75cm empty band above the footer's orange line.
  Now it's ~0.5cm (0.55pt + the footer's own -13.62pt shift = 14.17pt),
  measured against the real PDF. About two more Ordering Table rows now fit
  on page 1 without zooming.

## All Docs hover preview: page-hugging box

- `.hoverprev` used to be a fixed 40vw × 56vh box with the page PNG
  `object-fit:contain`ed inside, so a portrait page left wide empty bars on
  both sides. Now the box keeps its 56vh height but its width follows the
  image (`img{height:100%;width:auto}`), with only a 0.2cm side padding.
  `max-width:90vw` + `object-fit:contain` keep a landscape page whole.
- Because the box widens once the image loads, `showPrev`'s `img.onload`
  re-runs `movePrev` with the last pointer event (`hoverLastEv`) so the box
  still flips left of the cursor near the window's right edge.

## Expense Report: items re-sort by date only after you leave them

- Expense items used to re-sort and re-render the instant a date was
  complete, even while the user was still in that card. The card jumped
  to a new slot with no visible motion, and the next keystrokes landed in
  whichever card now sat in the old spot, which was often a finished
  expense. Now `onExpDateChange()` only marks the sort pending
  (`EXP_SORT_PENDING`/`EXP_SORT_ITEM`). A document `focusout` listener
  runs `expFlushSort()` once focus leaves that card.
- `expFlushSort(dest)` re-renders, then FLIP-animates every card from
  its old position. It also scrolls the moved card into view and gives
  it a short amber `.expmoved` glow. Focus is restored by item object plus
  the field's `data-f` (not by index), so a click into another card stays
  in that item after the re-render. During `focusout`, `activeElement` is
  not updated yet, which is why the destination is passed in as `dest`.
- Clicking another card's × button skips the flush, because a re-render
  between mousedown and mouseup would swallow the click.
  `removeExpRow()` flushes after removing the row instead.
- `collectExpData()` sends a date-sorted copy, so the PDF/preview is in
  date order even while the on-screen sort is still pending.

## Fixed: new users / password changes didn't work on other PCs

Report: adding a user (or changing a user's password) said it worked, but
logging in with it on another PC said wrong details. Cause: Settings >
Users > "+ Add / Save User" only wrote this PC's local `accounts_cache.json`
and set `accounts_dirty.flag`; other PCs only saw it after a separate
"Publish Changes to Cloud" click, which was easy to miss and also needed
the admin's own write key on that PC. While the dirty flag was set, this
PC also stopped pulling account changes made elsewhere.

- `accounts._apply_change(mutate)`: pull fresh `system/accounts.json` from
  R2, apply the change, push, read back to confirm, then update the local
  cache. `upsert_user`, `delete_user` and `change_own_password` use it.
  Any cloud failure raises `CloudSyncError` and nothing is changed, so
  `/api/accounts-save`/`-delete` return 502 with the real reason and the
  Users screen shows it in red instead of "Saved".
- Writes use `allow_bundled_write=True` (same key every install already
  carries). Safe because each change is applied to a fresh R2 copy, never
  a blind push of the local cache.
- The Publish button is now hidden unless this PC still holds edits left
  unpublished by an older version (`has_pending_changes()`). Publishing
  merges them over R2 (`_merge_pending`), keeping each user's own
  theme/profile/Google-link fields from R2.
- Login: if this PC's last R2 refresh failed (`LAST_REFRESH_ERROR`), the
  "wrong username or password" message also says it couldn't reach the
  cloud to check for new accounts.

## User Activity (Admin Tools): logins, logouts, who's active now

Admin Tools has a **User Activity** card under Users & Access: a live
"N active now" count with each active user and PC, and a 14-day
login/logout history filterable by user. Data comes from `activity.py`.

- One R2 object per app session: `system/activity/<UTC start day>/<id>.json`
  (`username`, `pc` = `COMPUTERNAME`, `windows_user`, `app_version`, `how` =
  password / google / resumed, `started_at`, `last_seen`, `ended_at`,
  `end_reason`). Each PC writes only its own objects, so there's no
  cross-PC write conflict like a shared log file would have.
- `_establish_session()` starts a session (ending any previous one as
  "switched account"); `/api/logout` ends it. A remembered login after an
  app restart has no live record in the new process, so
  `activity.ensure(session)` (in `_require_login()` and `/api/current-user`)
  starts a "resumed" one.
- A background loop rewrites every live session's object every 60s.
  "Active" = the object's R2 `LastModified` is under 180s old (R2's clock,
  not the PC's). A crash, power cut or lost connection shows up as
  "App closed or PC went offline" at the last heartbeat. Tray Exit/Restart
  and the in-app update call `activity.end_all()` so those end cleanly.
  Closing the window only hides it to the tray, so the user stays active.
- `/api/accounts-activity` is admin-only through the `/api/accounts` prefix
  gate. Opening the view deletes session objects older than 90 days.

## Expense Report: payment status per file (Paid, Rejected, ...)

- Every EXP row in All Docs has a **Set Status ▾** button. It opens a
  popover (`#paidmenu`, `openPaidMenu`/`saveExpStatus`) with the standard
  expense-report statuses, in workflow order: **Pending Approval**,
  **Approved** (approved, not paid yet), **Partially Paid**, **Paid**,
  **On Hold**, **Rejected**. "Unpaid" is not its own status:
  **Clear Status (Unpaid)** removes the status and the row goes back to
  the plain EXP pill.
- Paid / Partially Paid require "Paid to" (prefilled with the report's
  employee, suggests employees and previous payees). Every status takes an
  optional note (e.g. a partial amount or a rejection reason).
- `POST /api/doc-exp-status {rel, status, paid_to, note}` (EXP only; keys in
  `EXP_STATUSES`, mirrored by the JS `EXP_STATUSES`) stores
  `exp_status: {status, label, paid_to?, note?, by, at}` in the document's
  `.meta.json` and re-uploads that meta to R2, the same way
  `/api/doc-download` does, so every PC sees it. `/api/index` returns it as
  `r.exp_status`.
- A row with a status shows the status name in place of the EXP pill, a
  corner box + left edge in that status's color (`.row.expst.xs-<key>`,
  colors via `--xs`/`--xs-bg`/`--xs-line`), and "Paid to X" or the note
  beside the label.
- Note: editing an EXP into a different filename drops the old
  `.meta.json`, so the status (like `generated_by`) does not follow a rename.

## Faster live preview (big photos, double load, Fit to one page)

A colleague saw 7s+ per preview change in the Datasheet Generator. The cause
was the photos, not the PC: every preview sent each photo at full size and
Chromium decoded/embedded all of them again on every render. Measured with 4
photos: ~8s (4.6 MB JPEGs), ~30-95s (PNG product shots), ~0.9s after the fix.

- `app.py` `_shrink_photos_for_preview`: `/api/preview-draft` swaps every
  embedded photo over ~300 KB for a copy at most 1400px on its long edge
  (EXIF rotation baked in, aspect kept, cached by sha1). Preview only —
  Generate still renders the originals.
- `html_engine._render_html_to_pdf`: the datasheet's viewport-resize +
  second `set_content()` now only happens when the reused page's viewport
  is actually the wrong size (it used to reload every datasheet twice).
- `html_engine._fit_datasheet_to_one_page`: starts from the last zoom that
  fit (`_fit_hint`), so a preview usually settles in 2-3 renders instead of
  ~7. Same final zoom as the cold binary search (verified).
- Preview debounce 700ms → 450ms.

## Clickable live preview (click text or a photo → jump to its box)

Clicking text on the live preview scrolls to, focuses and flashes the box on
the left that holds it (caret on the clicked word); hovering outlines the
line first so you can see what's clickable. Clicking a Datasheet photo opens
that photo's Adjust panel; clicking a quotation item photo jumps to its item.

- Server: `/api/preview-draft` now also returns `click_map` from
  `_preview_click_map` — per page, every word's box (0..1 of the page) with
  its block.line id, and every embedded photo's box + payload key (matched by
  pixel size, then an 8x8 colour signature when sizes collide).
- Client (`previewClick` section near `showPreviewError`): matches by
  content, not by template tags — the whole clicked line inside a field
  wins, otherwise most words in common; numbers are normalised (1,234.00 ==
  1234). Calculated text (totals, amount in words) has no box and does
  nothing. Only on the live draft render; a Generated file's preview isn't
  clickable. Pan tool / Space-drag still pans instead of clicking.
- If a blur handler re-renders the list right after the jump (item
  descriptions do), the replacement box is refocused.
- The hover outline (`.pvhl`) sits inside each page's `.pvpagewrap` and is
  sized in % of the page, so zoom/Fit/resizer/window resize can't leave it
  stretched or misplaced (it used to be a fixed-position box measured once).

## Datasheet: finish-color hotbar, grouped Finish Options/Options, wattage on row tabs (2026-11-19)

- Finish Colors hotbar (`renderCatFinish`) shows Black/White/Grey plus every
  other picked color, so everything printed is visible and untickable there.
  `toggleCatFinish` now unticks a picked color even if it's no longer in the
  saved list (`CAT_FINISH_PRESETS`) — that's how a hidden "Nickel Black"
  kept printing with no way to remove it. More Colors lists such colors too.
- `build_ordering_table` merges Finish Options and Options into one shared
  cell spanning every row, like CCT/Beam Angle. Row count now comes from the
  non-merged columns only, so a long merged list no longer adds empty rows.
- The ordering-table row tabs show each row's wattage after its number.
- **Re-render every datasheet** (`rerender_all_datasheets`, app.py): rebuilds
  each CAT PDF in place from its JSON sidecar with the current layout,
  re-uploads it to R2, and keeps the old PDFs in
  `DATA_BASE/_datasheet_backups/<time>/` on that PC. Runs once by itself when
  `CAT_LAYOUT_VERSION` is bumped: the first PC to start the new version
  claims `system/cat_layout_version.json` in R2 after its first document
  sync and does the job; other PCs pick up the new PDFs via the normal sync
  (size-based). Also an Admin Tools button ("Update All Datasheets…",
  `POST /api/cat-rerender-all`). Bump `CAT_LAYOUT_VERSION` for any future
  layout change that existing datasheets should get.

## Crafting table: CCT / Beam Angle / Finish Options / Options entered once (2026-11-19)

- These four print as one merged cell for every row, so they're no longer
  edited per row. A **Same for every row** box above the row tabs lists
  each one's values (`+ Add CCT`, ▲▼ reorder, × remove). Finish Options is
  read-only there with an "Edit Finish Colors ▾" shortcut.
- `isCatOrdSharedColumn()` (CCT, Beam Angle, Options) is excluded from
  `catOrdLockstepCols()`, so these lists don't drive the row count and are
  untouched by add/remove/sort/drag of rows. Their `values` array is just
  the list; saved data shape is unchanged.
- `tidyCatOrdSharedCols()` (run on every render) drops blanks (except a
  trailing one just added) and duplicates, which also cleans up older
  datasheets that stored the same CCT on every row.
- `removeCatOrdValue`/`moveCatOrdValue` were referenced by
  `catOrdValueRowWrap` but never defined; they exist now.
- `build_ordering_table` skips a row whose every per-row cell is blank (or
  just "—"), e.g. LOTTA's leftover 8th row from when finishes were one per
  row. `CAT_LAYOUT_VERSION` bumped to 3 so the next release re-renders
  existing datasheets once more. The v2 run on 2026-11-19 took ~3 min for 30
  datasheets on PC-EDGAR (name order), so a datasheet opened before the job
  reached it still showed the old layout.

## Updates download only the changed files (delta updates, 2026-11-19)

Why updates were slow: every release's `OfficeTool-Payload.zip` is the whole
PyInstaller build (~125MB, ~3,900 files), and the in-app updater downloaded
and unpacked all of it every time. A normal release changes only a few files:
v1.1.101 → v1.1.102 changed 3 (`OfficeTool.exe`, `_internal/base_library.zip`,
`_internal/VERSION`), 14.6MB of the 125MB.

- `update_checker._try_delta_stage` runs first in `download_and_stage_payload`.
  It reads only the zip's central directory (the last 4MB, via HTTP Range),
  compares each file's size + CRC32 with the installed copy in
  `engine.DATA_BASE`, downloads only the byte ranges of changed files (8MB
  pieces, nearby ranges merged), and builds `_update_staging` from hard links
  (copy fallback) of unchanged installed files plus the new ones. The staging
  folder is identical to a full extract, so `_swap_and_relaunch` and its
  rollback are unchanged. No build.bat or release changes.
- Falls back to the old full download when not frozen, when more than 60% of
  the zip changed (e.g. a dependency upgrade), when the server ignores Range,
  or on any error. Which path ran is logged in `last_inapp_update.log`.
- GitHub's release CDN rejects suffix ranges (`bytes=-N` → 501), so the total
  size comes from a `bytes=0-0` request first.
- `Compress-Archive` writes backslash paths into the zip; member names are
  normalised to `/`.
- New progress phase `checking` (overlay text "Checking which files
  changed…") before `downloading`.
- Only installs that already run this code get delta updates: the first
  release that contains it is still downloaded in full by older installs.
- Verified in the cloud against the real v1.1.101 install → v1.1.102 payload:
  14.6MB downloaded, ~3.5s, staging byte-identical to a full v1.1.102 extract;
  a corrupted/missing installed file is re-downloaded; an install missing most
  files falls back to the full download.
- Finish Colors captions on the datasheet PDF (`_finish_label_layout` in
  html_engine.py): at most 2 lines, split between words into the most even
  pair, never mid-word ("Champagne Gold" used to print Champ/agne/Gold).
  A line over ~11 characters shrinks its font (down to 5px) instead of
  wrapping; the swatch cell widens to fit (`min-width:28px`, nowrap lines).
  `CAT_LAYOUT_VERSION` 4 re-renders existing datasheets with this.
- Size column header follows the typed values (`html_engine.size_header_for`,
  JS mirror `catOrdHeaderOf`): 3 numbers (85*85*53 mm) → "Size (L×W×H)",
  2 numbers → "Size (Ø×H)", rows of both kinds → "Size (Ø×H / L×W×H)".
  Only the standard Size labels switch; a custom header is left alone. The
  saved label is unchanged (display only), and saved standard widths are
  still looked up by the saved label. `CAT_LAYOUT_VERSION` 5.
- Ordering table rows were stretched by the shared cells: a CCT/Finish
  Options list taller than the rows it spans had its extra height spread
  over those rows (CSS Grid). The grid now has a trailing `1fr` filler row
  that the shared cells also span (`grid-template-rows: auto repeat(N,
  auto) 1fr`); a spanning item's extra height goes to a flexible track
  first, so real rows keep their own height. Filler cells continue the
  last row's background; with no overflow the filler row is 0 tall.
  `CAT_LAYOUT_VERSION` 6.
- Merge with Top/Bottom Right (2026-11-19): a merged zone prints only the
  left photo (extra1 / extra3), so a photo sitting only in Top Right
  (extra2) or Bottom Right (diagram) used to disappear on merge, both in
  the left boxes and in the PDF. `setCatImgMerged()` / `catMoveMergePhoto()`
  now move the right zone's photo (zoom/pan/mask, and caption if the left
  has none) into the empty left zone when Merge is ticked, and also when a
  saved datasheet is opened. `render_datasheet` in html_engine.py does the
  same fallback at print time for datasheets saved before this. A left zone
  that already has its own photo is never replaced.
- The last ordering-table row now has its own bottom line when the table has
  shared (merged) cells, and the empty filler area under it is plain white
  with no column lines, so the last row reads as a closed box instead of
  running on down beside a tall CCT/Finish list (SLMAR 16W report).
  `CAT_LAYOUT_VERSION` 7.
- Controls is now a shared column too (2026-11-19): entered once under
  "Same for every row" and printed as one merged cell, like CCT/Beam Angle/
  Finish Options/Options (`isCatOrdSharedColumn`, `merge_col_idxs`).
  `CAT_LAYOUT_VERSION` 8.
- The empty area under the last ordering-table row now takes the next
  row's alternating colour (`filler_bg`: shaded when the last row is white,
  white when it's shaded), per Edy's marked-up SLMAR screenshot.
  `CAT_LAYOUT_VERSION` 9.

## Datasheet dropdowns: input history per product (2026-11-20)

- The Ordering Table (Size, Model No., Power, CCT, Beam Angle, Input
  Voltage, Controls, Cut Out, Options) and Technical Specifications value
  dropdowns used to list every value ever typed on any datasheet (Edy's
  Size dropdown had dozens of other products' sizes). Each dropdown now
  shows only the built-in presets plus values entered on THIS datasheet.
- `CAT_INPUT_HISTORY` (`{kind: [normalized values]}`, spec values under
  `spec:<label key>`) is saved with the datasheet as `input_history`,
  restored by `populateCatForm`, cleared by `resetCatForm`. It grows from
  whatever the boxes hold (`catHistCollect`, run at the start of
  `renderCatOrdTable`/`renderCatSpecs`), so a value replaced later stays
  pickable on that product. Older datasheets start from their current
  values.
- Built-in presets are mirrored in JS (`CAT_HIST_SEEDS`,
  `CAT_SPEC_HIST_SEEDS`; keep them in step with `load_cfg`'s defaults).
  The catalogue-wide lists in config.json still grow and are still managed
  in Manage Lists; `catHistView`/`catSpecHistView` only filter them for
  display. Standard Fill still uses the full lists. No PDF change, so no
  `CAT_LAYOUT_VERSION` bump.

## Datasheet: "Bigger bottom photos" row split (2026-11-20)

- Photos section checkbox **Bigger bottom photos (shrinks Top Left/Right)**
  (`#cat-photo-rows-linked`) plus a **Bottom row** slider (50-85%,
  `#cat-photo-rows-bottom`). Saved as `photo_rows_split` (top row's %, 0 when
  off) and `photo_rows_bottom` (slider position, kept while off).
- `html_engine` clamps the split to 15-50. When set, `#rspt-top-row` /
  `#rspt-bottom-row` use `flex:<top> 1 0` / `flex:<100-top> 1 0` instead of
  the standard rules (top row grows first, max 220px), and the merged top
  row's auto-size is ignored. Off renders pixel-identical to before. Made
  for ORMA TRIM: thin reflector/accessory strips on top left the wide
  dimension drawing small in a short bottom box. `CAT_LAYOUT_VERSION` 10.

## Line items: build lights from datasheets made in the app (2026-12-04)

- Edy: datasheets generated in the app (Sololuce CAT, JSON sidecars under
  `cloud_documents/SOLOLUCE/CAT/`) now show up in a line item's 🔍 Find
  Product, listed first with their photo and a "Datasheet" tag. Their `rel`
  is `gen:<path under the CAT folder>`; `_resolve_datasheet_pdf` resolves
  that prefix, so `/datasheet`, `/datasheet-thumb` and `/api/product-options`
  all work for them unchanged. Summaries are cached per sidecar mtime
  (`_GEN_DS_CACHE`) since sidecars hold full-size base64 photos.
- `/api/product-options` for a `gen:` rel returns `generated_product_options()`
  (name, series, description, specs, ordering_columns, shrunk main photo)
  straight from the sidecar, no PDF parsing. The front end's
  `renderGenProductBuilderBody()` is the crafting table: one "Wattage"
  (variant) pick for the per-row columns (Power/Size/Model No./Cut Out/Lumen
  belong together on one row; blank cells inherit the row above), one pick
  each for the merged columns (CCT, Beam Angle, Controls/Dimming, Finish
  Options, Options), tick boxes to add spec lines (IP Rating on by default),
  and "Use the datasheet photo". The CODE: line reuses the datasheet's own
  `catOrdCodeOn`/`catOrdCodeSegment`, so it matches the sheet's code style.
- The picks are saved on the item as `items[i].build` so Edit reopens them.
  `/api/match-datasheets` also matches app-made datasheets by product name
  (whole word), so blurring the description keeps the attachment.
## Purchase Order (PO) — built like a Quotation (2026-12-04)

New doc type `PO`, its own sidebar entry / Menu tile / All Docs filter,
ported from the design handoff's `Purchase Order.dc.html`
(`templates_html/purchase_order.html`, `html_engine.render_purchase_order_pdf`).
It is an `HTML_DOC_TYPE` (PDF + JSON sidecar, editable again via All Docs →
Edit) and reuses the Quotation form almost entirely: `isQtnLike(t)` (JS) is
true for `QTN2` and `PO` and gates the rich-text company/description boxes,
the status bar, `collectQtn2Extra()` and the sidecar restore. Quotation-only
workflow stays `TYPE==='QTN2'`: the Approved → auto DO+INV prompt and the
Terms & Conditions builder.

- Client/Company card is relabelled **Supplier** for PO (same fields).
- Header: PO Number, Date, Required By, Project. No Type/Photo columns.
- Statuses (`PO_STATUS_LIST`): Draft, Pending Approval, Approved, Sent,
  Received, None. The one segmented control `#qtn2-statusseg-top` is
  re-rendered per type by `renderStatusSeg()`; Generate always goes through
  the status-confirm modal, like quotations.
- Terms & Instructions card (`#po-terms-card`): Delivery / Payment / Note
  plain-text inputs, sent as `po_terms`; defaults are the design's own text
  (`PO_TERMS_DEFAULT` in both JS and html_engine). Escaped server-side since
  the Jinja env has autoescape off.
- All Docs status pills now take a class with spaces replaced by `-`
  (`.statuspill.Pending-Approval`).
## Line item drag, pinned tab strip, Amount in Words fixes (2026-12-04)

- **Drag to reorder line items**: each item card has a ⠿ grip (shown when
  there are 2+ items). Only the grip is `draggable`, so selecting text in a
  description never drags the card; the card is the drop target and uses the
  shared `.dragrow` amber insert line. `itemDragStart`/`itemDrop`/`moveItem`
  in app.py; a move clears the multi-select and re-renders the preview.
- **Doc tab strip stays at the top**: `#v-build` is now a flex column
  (strip + `.wrap` filling the rest). The `.wrap` used to be 100vh-56px tall
  *under* the strip, so the page was one strip too tall and scrolling the form
  past its end scrolled the whole page and hid the tabs. The strip is also
  `position:sticky;top:56px` for the <980px stacked layout.
- **Amount in Words**: `html_engine._f` now reads "1,250.00", "AED 400",
  "1 250" (prices are free text; these used to count as 0, so totals and
  words said zero). `engine._num` strips commas/spaces the same way for the
  xlsx. `number_to_words` handles negatives, trillions, and rounds with
  ROUND_HALF_UP like `money()` so words always match the Total. The Tax
  Invoice PDF's Amount in Words was hard-coded blank; it's filled now.

## Datasheet: "SAME" tag for shared sizes / wattages (2026-12-04)

- One wattage can come in two sizes and one size in two wattages. Each real
  pair is its own Ordering Table row, and Edy keeps the shared ones next to
  each other. `build_ordering_table` marks a Power or Size cell whose value
  equals a neighbouring cell (`cell.same`) and picks the arrow automatically
  (`cell.same_dir`): row above first, then the cell to the left, then
  below/right only if that cell isn't already tagged. Only the copy gets
  the tag. The tag is one inline SVG (rounded box + "SAME" text + arrow
  rotated to that direction) with fixed coordinates, so text and arrow sit
  exactly in the middle of every tag; the earlier HTML span version snapped
  to different sub-pixel spots per row. No merging, no new colors, Cut Out untagged
  (it follows Size, and the tag would wrap there). `CAT_LAYOUT_VERSION` 11.
- Edy rejected merged cells, colored edges/frames, group shading, ditto
  marks, arrows, asterisks and numbered badges first; also "SAME AS 5W"
  (the row above is always the match, so plain SAME is enough).
- The line-item Product Builder picks Wattage first, then only the sizes
  that exist for that wattage (`gpbFillSizes`).

## Motion and sidebar polish from the shared skills audit (2026-12-04)

- Hovering the sidebar used to widen it from 64px to 212px inside the flex
  row, so the whole page reflowed 148px every time the mouse crossed it.
  Hover/focus/brand-popup expansion now overlays the page: `.rail` gets
  `margin-right:-148px` alongside the width (same transition curve, so the
  sum stays 64px every frame). Only `.manualpin` (dragged open) pushes the
  page. `initRailResizer()` sets an inline `marginRight` during the drag so
  the page holds still until release.
- Popovers, modals and doc tabs no longer overshoot: `brandOpen`/`doctabIn`
  start at scale .95-.96 with `cubic-bezier(.23,1,.32,1)`. Sidebar icons no
  longer swell on hover. Permission pills, brand cards, doc-tab close,
  toast (opacity+transform only) and the update dot (3 pulses, then still)
  were shortened or calmed.
- Hover movement (translate/scale) is gated behind
  `@media (hover:hover) and (pointer:fine)`. `prefers-reduced-motion`
  now applies app-wide (spinners excluded).

## Line item description format + bigger photo box (2026-12-04)

- Edy's standard line-item description (from a screenshot), used by both
  Product Builders (`composeGenProductLines` for app-made datasheets,
  `composeProductBuilderLines` for catalog PDFs, both via `pbFormatLines`):
  1. `NAME WATTAGE FINISH` (e.g. `AQUA 5W BLACK`)
  2. `CCT | Beam | IP | Voltage | Dimming` (+ Options / other ticked specs)
  3. **`SIZE: 90*70 mm | CUTOUT: 85`** (`pbDim` drops Ø, × → *, "mm" spaced)
  4. **`BRAND: SOLOLUCE`**
  5. **`CODE:SLAQU-5W-D1-27-38-...`**
  Lines 3-5 are bold. Quotation/PO (richbox) get `<b>` HTML (`pbLinesHtml`);
  textarea types get plain text, and the bold comes from the renderers:
  `engine._bold_desc_lines` writes Excel rich text for INV/DO cells, and
  `html_engine._plain_desc_html` escapes plain descriptions and bolds lines
  starting SIZE:/CUTOUT:/BRAND:/CODE: on the Invoice, Delivery Order,
  Proforma and Credit Note PDFs (already-HTML text is left alone).
  An Input Voltage spec is ticked by default next to IP Rating.
- Product photo box on QTN/INV/DO/PI/CN PDFs: 44px → 48.4px (+10%), with a
  5% inner padding (2.4px), white background and `object-fit:contain` so the
  whole fitting shows inside the frame. Photo column 50px → 58px.

## Closest past price per client on line items (2026-12-04)

- Edy: when entering a line item for a client (e.g. LTS), show the price we
  gave that same client for the closest past item, since an exact match on
  every light detail is rare. Each priced line item (QTN2/PI/INV/PO, any
  type whose `COLS` has `price`) gets a `.pricehint` box under the
  description with up to 3 past items: price, doc + number, date, a match
  %, the past description, red chips for details that differ (Wattage,
  CCT, Size, Beam, Dimming, Finish, IP; "then" vs "now") and a green
  "Same ..." chip. **Use** puts that price in the line.
- `price_match.py` does the matching on the description TEXT (first line +
  `CODE:` line), not the builder's structured picks, so it works on years
  of hand-typed legacy items and survives description-format changes.
  Identity (model code prefix, else shared name words) weighs 40, then
  wattage 15, CCT 10, size 10, beam 8, dimming 7, finish 5, IP 5; a detail
  only one side states gets 0.7 credit, a conflict 0. Identical CODE: = 100.
- `POST /api/price-suggest {company, type, items:[{key,description}],
  exclude}`: sales docs (QTN, QTN2, PI, INV) for the client; a PO only
  looks at past POs for that supplier. Company match is token based
  (`same_company`: "LTS" = "LTS TRADING LLC" = "LTS QTN" folder). Items
  are cached per file mtime (`price_match.cached_items`), the folder scan
  for 60s. The document being edited (`EDITING`) is excluded.
- Front end: `suggestPricesFor([i])` runs on description blur and after
  Product Builder insert, `suggestPricesAll()` on every Company change
  (debounced 450ms). Results live in `PRICE_SUGG` (WeakMap by item
  object), so re-renders and drags keep them and nothing is saved into
  the document.
## Currency per document (2026-12-04)

- Build's "Currency, Discount & VAT" card has a Currency dropdown (AED
  default, plus USD, EUR, GBP, SAR, QAR, INR, CNY), saved as
  `data["currency"]` via `collectDiscVat()` and restored by
  `restoreDiscVat(discount, vat, currency)`. An unknown code from an older
  file is added to the list so it survives a re-save. No conversion: the
  prices typed are taken as already in that currency.
- `html_engine.doc_currency(data)` (default AED) feeds every priced PDF
  (Quotation, Tax Invoice, Proforma, Payment Receipt, Credit Note, Purchase
  Order): the Total, "All amounts in X", and Amount in Words. Subunits come
  from `CURRENCY_SUBUNITS` (Fils, Cents, Pence, Halalas, Dirhams, Paise,
  Fen). Only 2-decimal currencies, since `money()` prints 2dp.
- Tax Invoice xlsx: a non-AED invoice labels its total row
  "TOTAL AMOUNT (USD)"; `read_summary_block` reads the code back, so Edit
  keeps it. AED stays "TOTAL AMOUNT" exactly as before.
- The currency carries over to DO+INV from an Approved quotation
  (`_generate_do_and_inv(currency=...)`, stored on the submission) and to
  PI/RV/CN/INV made from the All Docs "Generate" menu. The finance ledger
  stores each invoice's `currency`, but Statement of Account still sums
  everything as AED.

## Purchase Order: Item List mode (2026-12-04)

Edy's "item list" (sent to a supplier to prepare an order or check
availability, with a box-sticker label per item) is a mode of PO, not a new
doc type. `#po-mode-card` (Purchase Order / Item List seg) sets `PO_MODE`;
saved as `data.po_mode='list'` in the sidecar, restored on Edit.

- List mode swaps `COLS.PO` for `COLS.PO_LIST` (Item Name, Brand, Power,
  CCT, Size, Beam Angle, Finish, Control, IP Rating, Code, Unit, Qty; no
  price) and hides Discount/VAT and Terms cards.
- `ilParse(desc)` fills the `il_*` fields from the standard Product Builder
  description format (line 1 NAME POWER FINISH, CCT/beam/IP/control on
  line 2, SIZE:/BRAND:/CODE: lines). Brand defaults to SOLOLUCE.
  `ilAutofill` only overwrites a field that is blank or still equals the
  last auto value (`it.il_auto`), so hand edits survive description changes.
- Output: landscape PDF (`templates_html/item_list.html`,
  `html_engine.render_item_list_pdf`, dispatched from
  `render_purchase_order_pdf`) plus an Excel copy beside it
  (`html_engine.write_item_list_xlsx` → `engine.build_item_list_workbook`).
  The PDF + JSON sidecar stay the editable original; the xlsx is extra and
  is deleted/replaced with the PDF. Labels column = SOLOLUCE wordmark
  (`static/doc_html/sololuce-wordmark.png`) + Name, Code, Power, CCT, Size,
  IP Rating, Control, Beam Angle.
- All Docs shows "ITEM LIST" for these rows (`/api/index` reads the sidecar
  for PO xlsx records too) and Edit goes through the sidecar, not the xlsx.
- **Short Input Voltage code** (Edy, 2026-12-04): the code half of an
  Input Voltage cell and its CODE/Ordering Code segment use
  `voltageOrderCode` (JS) / `html_engine.voltage_order_code`: mains keeps
  the first two digits of its top value (220-240V → `24`, 230V → `23`,
  380-415V → `41`, 110-120V → `12`), a wide universal range adds U
  (100-240V → `U24`), DC adds DC (24V DC → `24DC`, so it can't clash with
  mains `24`). `voltageShortCode` is still the unit-stripping compare key.
  Older datasheets are rewritten at render time by
  `html_engine._shorten_voltage_codes` (cells + Ordering Code Example, one
  regex pass). `CAT_LAYOUT_VERSION` 12.

## Revisions menu on All Docs rows (2026-12-04)

- Every revision is its own file (`R#` in the filename). `/api/index` now
  returns one row per document, its newest revision, with `revisions`
  (every revision, newest first) via `_collapse_revisions` (grouped by type
  + number + brand; only convention-named files, legacy ones stay single).
  `scan_all` marks those with `parsed`.
- Each row has a **Revisions ▾** button (`openRevMenu`/`#revmenu`): per
  revision Open (native PDF/xlsx), Edit (same routing as the row's Edit,
  `revEdit`) and Remove (click twice; goes to the Recycle Bin through
  `/api/alldocs-delete`).
- Save rule (Edy): `/api/generate` → `_apply_revision_rule`. Editing an
  older revision when newer ones exist never overwrites it; the save becomes
  latest+1 (edit R1 while R3 exists → R4). Changing the Rev number on the
  latest also keeps the old file (it used to be deleted as a rename). The
  edit banner, title and the red confirm step say which R# will be created;
  the response carries `rev`/`new_revision`/`rel`, and the editor then keeps
  editing the new revision. A new INV revision replaces its older ledger
  entries (keeping a Paid flag) so income isn't counted twice.

## Datasheet photos: join arrows, incl. tall joins (2026-12-04)

- The Photos section's 2x2 zones (`.catzones` grid) have a round arrow
  button between each pair of neighbours (`#cat-join-top/bottom/left/right`,
  `toggleCatPhotoJoin`). Click joins the two zones, click again splits. The
  old "Merge with Top/Bottom Right" checkboxes are gone; Auto-size/Custom
  height only show while Top Left + Top Right are joined.
- `CAT_PHOTO_JOINS` maps each join to its master zone and flag: top/bottom
  are the existing side-by-side merges (`extra_photo_1_merged`,
  `extra_photo_3_merged`, master = left); left/right are new tall joins
  (`extra_photo_1_vmerged` = Top Left + Bottom Left, `extra_photo_2_vmerged`
  = Top Right + Bottom Right, master = top). Side-by-side and tall joins
  share zones, so turning one kind on splits the other kind
  (`catNormalizePhotoJoins` on load; html_engine also ignores tall joins
  while a side-by-side one is on). An empty master takes the partner's
  photo (`catMoveJoinPhoto`, and the same fallback at print time).
- Print: `html_engine` builds `photo_vcols` (left/right columns) when a tall
  join is on, and the template renders `#rspt-vblock` (two columns, same
  273px basis and row rules as the two-row layout). `alignRsptBottomRow`
  trims `#rspt-vblock` when there's no `#rspt-bottom-row`.
  `CAT_LAYOUT_VERSION` 13.

## One live preview panel per tool (2026-12-05)

Edy: the single shared preview panel loaded slowly and sometimes showed the
wrong document, especially after switching tools or brand (profile).
Causes: one panel and one request sequence for every tool, so a slow render
for the tool you'd just left could still occupy the single serial Chromium
worker (html_engine's render queue) or land on screen; every tool/tab switch
re-rendered from scratch; the server rendered with `config.json`'s brand at
render time; and switching brand never re-rendered the preview at all.

- `#previewbox` now holds one `.pvtool[data-t=<TYPE>]` panel per tool,
  created by `pvPanel(t)` (each with its own `.empty`, `img.pvimg`,
  `.pvpages`). Use `pvImg()`/`pvEmpty()`/`pvPagesEl()`, never fixed ids.
- The `preview*` globals always hold the ACTIVE tool's state;
  `pvActivate(t)` (called by `setType`) swaps them with `PV_STATE[t]`,
  including scroll position. Hidden panels keep their loaded pages.
- `runPreview` is per tool (`PV_SEQ`/`PV_INFLIGHT`/`PV_PENDING`). Each
  request body is fingerprinted (`pvHash` → `previewSig`); identical data
  to what's showing does nothing, and `PV_CACHE[t]` (8 renders, 4 min, under
  the server's 5 min draft sweep) shows a recent identical render with no
  request. A response for a tool you've left is stored for that tool's panel
  (`pvStoreBackground`), never shown in the current one.
- Requests send `X-Preview-Slot` (`<window id>:<TYPE>`) and `X-Preview-Seq`.
  `_pv_register` in app.py hands `html_engine.set_render_skip_check()` a
  check, so a render still waiting in the worker queue is skipped
  (`RenderSuperseded` → `{"superseded":true}`) once the tool has a newer
  request or the window asked for another tool.
- The payload carries `brand: BRAND`; `/api/preview-draft` renders with it
  (falls back to `current_brand()` if unknown or outside the user's
  `brand_lock`). `setBrand` clears every tool's cached preview and
  re-renders the open tool.
- **Typing froze while the preview updated** (Edy, same day). With a few
  big photos, every preview request and every 5s draft autosave sent the
  whole form with full base64 photos (~46 MB with three 11 MB JPEGs). The
  browser copies that body on its main thread, about 0.8s per send, so keys
  landed seconds late (measured up to 5s). Photos are now uploaded once
  (`pvRefPhotos`/`pvPhotoId` → `POST /api/photo-cache?id=&h=<data URI
  header>`, raw bytes into `DATA_BASE/_cs_photos/`, swept after 3 days) and
  payloads carry `pvphoto:<id>`. `/api/preview-draft` and `/api/drafts`
  swap refs back with `_resolve_photo_refs` (drafts get the byte-identical
  original); unknown ids return `{"missing_photos":[...]}` and the page
  re-uploads. `docSig` uses refs too, and autosave skips when nothing
  changed (`LAST_AUTOSAVE_SIG`). Generate still sends full photos. After:
  key lag under 35ms with the same photos.

## Per-category document access + live permission changes (2026-12-05)

- Admin Tools > Users & Access: "Blocked document types" is now a
  **Document access** grid, one row per All Docs category (Quotations incl.
  legacy QTN, Tax Invoices, Delivery Orders incl. scanned, Purchase Orders,
  Sololuce Datasheets, Expense Reports, Proforma Invoices, Payment Receipts,
  Credit Notes) with Full / Add new / View only / Hidden, plus "Set all".
  Saved as `doc_access {TYPE: level}` (`accounts.DOC_ACCESS_LEVELS`,
  `normalize_doc_access`); `blocked_doc_types` is still written (= the
  Hidden ones) so older installs keep hiding them. PO was added.
- Server enforcement (app.py `doc_access_level`/`doc_access_ok`): a
  document's category is its folder (`cloud_documents/<BRAND>/<TYPE>`,
  SCANNED_DO = DO). `resolve_rel(..., need=)` skips folders below the
  needed level, so every preview/download/print/open route refuses a Hidden
  category for free. Delete/clone/move/file-op/expense status need Full;
  `/api/generate` needs Add new (Full when `replace` is set);
  `/api/preview-draft` needs Add new. The Recycle Bin list/restore/purge
  follow the deleted document's category. `/api/index` rows carry
  `access`; All Docs shows View instead of Edit and hides revision
  Edit/Remove and Set Status for non-Full rows. Rail buttons / Menu tiles
  need Add new; All Docs tabs hide for Hidden.
- Live changes: `_sync_session_perms()` re-reads the account (local cache,
  refreshed from R2 every 8s) on every request and on `/api/current-user`;
  a removed account is logged out, a new brand lock moves the PC to an
  allowed brand. The page polls `/api/current-user` every 10s
  (`checkAccessChanged`) and re-applies the UI, leaving any screen the user
  just lost. `accounts.load_accounts` caches by mtime+size, and
  `_write_json` now writes temp + `os.replace` (retried on Windows locks)
  so a mid-write read can't log anyone out.

## Admin Tools additions + forgot password (2026-12-05)

Edy asked for all 12 recommended Admin Tools additions plus a "Forgot
password?" flow on the login page. Every `/api/admin/*` route is admin-only
(prefix gate in `_require_login`, same as `/api/accounts`).

- **Audit log** (`audit.py`): `audit.log(action, user, **details)` never
  raises. Each PC keeps a per-day JSON list in `DATA_BASE/_audit/` and pushes
  it every 30s to `system/audit/<day>/<pc>.json` (one object per PC, so no
  write conflicts). `_audit_after` (after_request) logs successful POSTs:
  generate/edit/delete/clone/move/download/print/status/user changes. Kept
  400 days. Admin Tools: filter by days/user/action/search, Excel export
  (`/api/admin/audit-export`).
- **Backups** (`backup.py`): each PC makes one zip a day (90s after start,
  then checked hourly): every `system/` object except activity/audit/backups/
  profile pictures/pcs, a manifest of `documents/`, plus this PC's
  config.json, finance, submissions, drafts and clients. Local copy in
  `DATA_BASE/_backups/` (14 kept), cloud copy in `system/backups/<day>/<pc>.zip`
  (30 days). Restore picks shared and/or this-PC parts and always makes a
  "before-restore" backup first. Background threads are skipped when
  `OFFICE_TOOL_NO_BACKGROUND` is set.
- **PC health** (`pc_health.py`): every 5 min each PC writes
  `system/pcs/<pc>.json` (version, disk, last doc sync, cloud ok, uploads
  waiting, last backup, logged-in users via `activity.live_usernames()`).
  Issues: old version, not seen for a day, no cloud, uploads waiting, <5 GB.
- **Suspend / sign out everywhere**: account fields `suspended` and
  `session_epoch`. `_sync_session_perms` logs a session out when the account
  is suspended or its epoch is higher than the one stored at login. The last
  active admin can't be suspended or demoted.
- **Password rules**: `accounts.check_password_rules` (8+ chars, not trivial)
  on every new password; 5 wrong tries lock that username for 15 min on that
  PC (`_LOGIN_FAILS`). Admin-set passwords set `must_change_password` (form
  checkbox, on by default); the server answers 403 to everything except
  `_MUST_CHANGE_OK` until the user picks their own (`#forcepwmodal`).
- **Forgot password**: login page → `/api/password-reset-request` (public)
  stores a request in `system/password_resets.json` with a sha256 of a secret
  token; the token lives only in that browser's `localStorage['cs_pwreset']`,
  so knowing a username isn't enough to finish a reset. Admins see a red badge
  on the Admin Tools button (`admin_alerts` in `/api/current-user`, cached 20s)
  and approve in "Waiting for You". The login page polls every 15s; once
  approved (valid 24h) "Reset My Password" calls
  `/api/password-reset-complete` → `accounts.reset_password` (also bumps
  `session_epoch` and clears the lockout). Same answer whether the username
  exists or not.
- **Shared admin rules**: `system/admin_rules.json` (`load_admin_rules`,
  cached 30s, local fallback `admin_rules_cache.json`): `approval_amount`
  per type, `numbering[BRAND][TYPE] = {start, locked}`, custom
  `role_templates`. Built-in templates (Sales/Accountant/Storekeeper/Viewer)
  live in the page (`BUILTIN_ROLE_TEMPLATES`); applying one only fills the
  user form.
- **Approvals**: per-user `max_discount` (%) and per-type amount limit.
  `/api/generate` (non-admin, QTN2/PO/PI/INV) returns 403 `needs_approval`
  unless an approved request in `system/approvals.json` matches type + number
  + company with total and discount ≥ the current ones. The page shows
  `#apprmodal` → `/api/approvals-request`, then polls `/api/approvals-mine`.
- **Numbering**: `_next_number_for` = max(highest+1, admin start). Locked
  types make a non-admin's new document use the next number, or an existing
  number of the same client (a revision). Admin Tools lists duplicates and gaps.
- **Own documents only** (`own_only` list on the account): `own_doc_ok` in
  `resolve_rel` and `/api/index` hides files whose meta `generated_by` isn't
  this user.
- **Dashboard** (`/api/admin/dashboard`), **Accountant export**
  (`/api/admin/export-accountant`: Documents, Invoice ledger, Expense
  reports sheets) and **E-invoicing check** (`/api/admin/einvoice-check`:
  buyer TRN/address, duplicate numbers, date, qty/price, VAT, non-AED, our
  own TRN) all scan the current brand's folders via `_scan_brand_docs`.

## Datasheet: shared size printed as a faded copy (2026-12-08)

- Replaces the "SAME" tag (removed, Power included). Edy leaves Size and
  Cut Out blank on rows that share the size above ("a skipped sizing after
  the first one means same size and cutout"). `build_ordering_table` fills
  such a blank cell from the row above and flags it `inherited`; the
  template gives it class `inh-ghost` (light grey `#c2bdb6`, not bold).
  Cut Out / Lumen spacers are recomputed afterwards so rows stay aligned.
  Edy chose this over a bracket line and a plain repeat. `CAT_LAYOUT_VERSION` 14.

## Datasheet dropdowns: pin a value for future datasheets (2026-12-08)

- Edy: a value typed on one datasheet (e.g. a new "Recessed Mount") should
  be pinnable so every future datasheet offers it. A pin button (line icon, amber when on) sits next to
  each Technical Specifications value and each Ordering Table value whose
  column has a history kind (`catHistKindOfCol`). Built-in presets
  (`CAT_HIST_SEEDS`/`CAT_SPEC_HIST_SEEDS`) are always offered and get no pin.
- Stored in config.json `cat_pinned` `{kind: [normalized values]}` (kind is
  `cct`/`size`/... or `spec:<label key>`), via `GET /api/cat-pinned` and
  `POST /api/cat-pinned-toggle`. `catHistView`/`catSpecHistView` show
  presets + this datasheet's own history + pinned values. Clicking a lit pin
  unpins. No PDF change, so no `CAT_LAYOUT_VERSION` bump.

## Updates ask before restarting (2026-12-08)

- Edy: auto-update must not restart the app straight away, since the user may
  have unsaved work. The automatic check (`auto_update` pref) and the tray's
  "Update" item now open `#updateaskmodal` (`askBeforeUpdate()`): it asks the
  user to save, lists an open Edit-mode document / open document tabs, and
  starts only on **Update now** (which first runs `autosaveDraft()`, then
  `runTrayUpdate()`). **Later** snoozes the automatic prompt for an hour
  (`UPDATE_SNOOZE_UNTIL`); the rail Update button / Update Center still work.

- Later is now iPhone-style (Edy, same day): it swaps the buttons for
  choices — remind in 1 h / 4 h, **Install tonight** (10 PM, `autosaveDraft()`
  first; falls back to asking if a doc is open in Edit mode or the app was
  closed and it's >30 min late), remind tomorrow 9 AM, or a picked
  date+time. Stored in localStorage `cs_update_later`
  (`updateLaterGet/Set`), checked every 30 s by `updateLaterTick()`, and
  mirrored into `UPDATE_SNOOZE_UNTIL` so the 5-min auto check stays quiet.

## Samples: Sample DOs + tracker (2026-12-11)

Edy: track items given out as samples. New rail item / Menu tile **Samples**
(`#v-samples`, `loadSamplesView`) with two modes (`#smpmodeseg`):

- **New Sample DO**: client (fills contact/phone/email/address from the
  Clients database on an exact name match, `smpFillClient`), project, date
  given, return-by date (1 week / 2 weeks / 1 month chips, default 2 weeks),
  purpose, our contact, notes, items (description/unit/qty). A live
  preview sits beside the form, laid out like Build (`#smp-new.fcwrap`:
  `.left`, draggable `#smpresizer` sharing `--leftw`, `.right` with the same
  `.previewtoolbar`: hand/Space pan, Fit with page-by-page wheel, Single/
  Double, zoom -/+ and Ctrl+scroll, page count; `smpRenderPages` etc.).
  `smpSchedulePreview` runs 450ms after any change, newest response wins
  via `SMP_PV_SEQ`. `/api/samples-preview` renders a half-filled form
  (`lenient`). Generate is `/api/samples`. A Sample DO is a real DO: `_next_number_for("DO")`, DO
  folder, xlsx + PDF, cloud backup, All Docs. So the next normal DO continues
  after it. The PDF is `delivery_order.html` with `sample` on: title
  "SAMPLE DELIVERY NOTE", Return By instead of LPO No, Unit + Qty columns, and
  a "Samples on a returnable basis" box.
- **Sample Tracker**: KPI tiles, Pending / Overdue / Collected / All filter,
  search. Each card shows items given / returned / pending, due or overdue
  days, and actions: Mark Collected (per-item returned qty, partial allowed),
  Change Return Date, Client Kept It, Reopen, Open DO, History.

Storage: the tracker record is `meta["sample"]` in the DO's `.meta.json`
(`status` out / partial / collected / kept, items with `returned`, `history`).
`/api/samples` globs `*.meta.json` in the brand's DO folder, one card per DO
number (highest revision wins). `/api/samples-status` writes the meta and
uploads it to R2 (`_save_sample_meta`); every action appends to `history`
so the meta's size changes and the size-based document sync pulls it to
other PCs. Access follows the DO category (view to see, Add new to create or
mark collected). All Docs shows a "Sample · <status>" pill on those DO rows.
Editing a Sample DO via All Docs keeps it a sample: `api_generate` reads the
old meta (`sample_carry`), renders with `data["sample"]`, refills units (the
DO xlsx has no unit column) and `_carry_sample_meta` puts the record on the
saved file, keeping returned quantities by item position.

## Datasheet: Input Voltage shared, Venera header, multi-source Power totals (2026-12-14)

- Input Voltage is a shared column like CCT/Beam Angle/Controls: entered once
  under "Same for every row" (`isCatOrdSharedColumn`) and printed as one
  merged cell (`merge_col_idxs` in `build_ordering_table`). The line-item
  Product Builder treats it as a merged pick (`GPB_MERGED`).
- The header product name prints in **Venera** (`venera_src`, any of
  `static/fonts/venera.woff2/.otf/.ttf`; Neuropol only if no Venera file is
  bundled). Use Venera for datasheet headers from now on.
- A multi-source Power ("2*9W", "3x15W") prints its total in Technical
  Specifications ("18W"). Form: `catPowerTotalText` in
  `formatCatSpecPowerValue`. Render time: `html_engine.spec_power_totals`
  rebuilds the Power/Wattage spec from the Ordering Table's Power column, so
  existing datasheets get it on the bulk refresh. The Ordering Table keeps
  "2*9W". `CAT_LAYOUT_VERSION` 15.

## Datasheet dropdowns share values across a family (2026-12-14)

- Edy: when a datasheet is part of a family (Family card), its Ordering
  Table and Technical Specifications dropdowns also offer every value
  entered on the family's other datasheets. `GET /api/cat-family-history
  ?family=&exclude=` returns each other member's `input_history`, ordering
  column values and spec values (no photos); `loadCatFamilyHistory()` (run
  from `refreshCatFamilyLinked`, and when the family box is unticked)
  normalises them into `CAT_FAMILY_HISTORY`, which `catHistView` /
  `catSpecHistView` include. Values missing from this PC's catalogue lists
  are appended, so a value typed on another PC still shows. Never saved
  into the datasheet's own `input_history`. No PDF change, no
  `CAT_LAYOUT_VERSION` bump.
- All Docs: a datasheet row whose sidecar has a `family` gets a
  **Family N ▾** button (`openFamMenu`, `#fammenu`, same look as the
  Revisions menu). It lists every product in that family (this one marked),
  each with Open (PDF) and Edit (View for non-Full access). `/api/index`
  adds `family` to CAT rows from the sidecar; members come from `INDEX`.
- Half-typed values (Edy, 2026-12-14, v1.1.118 showed "D, Di, Die, ...
  Die Cast Aluminiu" in every dropdown): Custom… boxes write each keystroke
  into the form and any re-render while typing ran `catHistCollect`, so
  every prefix went into `input_history`. It was invisible until the family
  sharing appended history values missing from the catalogue lists.
  `catHistCollect` now skips the value of the focused text box
  (`catHistTypingValue`), and `catHistPruneTyping` drops any history entry
  that is the start of a longer entry in the same list (spaces/case
  ignored), unless the form uses it or it's a preset/pinned. It runs on
  every collect (own history, cleaned in the file on the next save) and on
  the merged family history.

## Wattages print with no space before W (2026-12-14, layout v16)
- Edy: "2*9 W" next to "9W" in the Ordering Table looked mixed; keep every
  wattage without the space. `html_engine.tidy_watt` (JS `catTidyWatt`)
  turns digit + space/nbsp + W into digit + W ("100 lm/W" and "Watts" are
  untouched). Applied at render to the Power column and the Power/Wattage
  spec line, when a datasheet is opened in the editor, in the Product
  Builder/family data from sidecars, and to the Power preset list (dupes
  like "9 W"/"9W" merge). Custom-typed wattages are saved as "2*9W"
  (`appendCatSpecSuffix` glues W with no space). CAT_LAYOUT_VERSION 16 so
  every existing datasheet re-renders on the next release.

## "Acsessories" auto-corrected on datasheets (2026-12-19, layout v17)
- Edy: "Optional Acsessories" was typed as a photo caption on 7 datasheets
  (SANZIO-RT/-TL/-S-T/-S-TL, ORMA-TRIM/-TRIMLESS, VIANA). `html_engine.fix_typos`
  (regex `_ACCESSORY_RE`, keeps the typed case) corrects Acsessories /
  Acessories / Accesories / Accessory variants in every text field of a
  datasheet's data, skipping data: URIs. Applied in `render_datasheet_pdf`
  (preview + PDF), on CAT Generate before the sidecar is saved, and in
  `rerender_all_datasheets`, which also rewrites a sidecar it corrected, so
  Edit and the history suggestions show the right word. CAT_LAYOUT_VERSION 17.

## Notes box on Quotations and Delivery Orders (2026-12-17)

QTN2 and DO forms have a "Notes" card (`#notes-card`, `#doc-notes`, shown
by `hasDocNotes(t)`). One note per line, saved as `data.notes`. Printed as a
NOTES box in the Terms style: QTN2 above Terms & Conditions, DO under the
items table (both templates, `{% if notes %}`, escaped in html_engine via
`_clean_notes`). The DO xlsx writes "Notes:" + lines into the template's
empty merged block under the items (C18:I20, shifted by the expanded rows).
Markdown sidecar gets a "## Notes" list. Saved phrases are the managed list
`doc_note_phrases` (Settings > Manage Lists, "Saved Notes"): chips insert a
phrase as a new line, "★ Save as phrase" stores the selected text or the
cursor's line, and a chip's × removes it on a second click.
Notes history: on Generate, each note line goes to `doc_note_history`
(newest first, max 40, no repeats, saved phrases skipped) and shows under
"Recently used" on the Notes card (8 shown, "Show all"). Each entry has a
two-click ×, plus "Clear all"; also in Settings > Manage Lists.

## ADS documents: own look, website and bank (2026-12-17)

- Every HTML doc template reads its accent colours from `theme`
  (`html_engine.brand_doc_style`: rule, accent, pill, thead, total, edge,
  primary...). Artemis keeps navy/amber (pixel-identical). ADS
  (`ads_theme`): black text with soft grey labels, dark grey blocks
  (table header, total bar, status badge; `ADS_SHADE` 1 = graphite
  #3d3f43, Edy's pick) and every line/separator in the logo red
  (#e5484d). ADS docs print the ADS logo, "ADS Lighting L.L.C",
  adslightings.com and the ADS bank (Al Maryah Community Bank; also in
  templates/ADS/INV.xlsx). ADS P.O. Box/phone/TRN are still unknown, so
  those header lines are hidden (`{% if company.poBox %}` etc.).
- Tax Invoice prints "Order Number" for the `qtn_number` field (PDF,
  INV.xlsx I5, form label); reading old invoices accepts both labels.

## Tax Invoice form: Proforma switch (2026-12-17)

- `#inv-kind-card` (Tax Invoice / Proforma Invoice) on the INV form sets
  `INV_KIND`. The form stays INV; `invKindForSend()` turns the payload into
  `doc_type:'PI'` (valid_until = date + 14 days, company line dropped from
  the customer block) for Generate and the preview. Number uses PI
  numbering; drafts/tabs keep `doc_type:'INV'` + `inv_kind`. PI PDFs now
  show a Discount row when discount is on. PI files are still not editable
  from All Docs (not in `EDITABLE_HTML_DOC_TYPES`).
- Numbering fix (2026-12-17): flipping the switch on an open file (just
  generated, or opened with Edit) kept `EDITING`, so Generate sent the Tax
  Invoice as `replace` and the server deleted it while saving the PI; its
  number then came back as "next" and was reused. Now the switch makes a
  NEW document of the other kind (`INV_SWITCH_BACK` restores the open file
  and its number when switched back), `/api/generate` never deletes a
  `replace` file of another category, `nextNumber()` ignores stale
  replies (`NN_SEQ`), a generated PI stays the open file (`EDITING=r.rel`),
  and CLEAN_SIG comes from the form data (not the PI copy) so a finished
  Proforma isn't autosaved as a draft.

## Admin Tools: tabs + People grid, access per brand (2026-12-17)

- Admin Tools is split into tabs (`.admtabs`, `admTab()`): People, Waiting
  for you, Overview, Documents, Backups & safety, Setup. Every card in
  `#settings-admin-panel` carries `data-admtab`. The Settings view widens
  to 1120px while Admin Tools is open.
- "Users & Access" became the People card: person list on the left, and a
  grid per person (documents down the side, brands across the top; click a
  cell to cycle Edit/Add/Look/Hidden, click a brand name to set the whole
  column), "Can open X" tick boxes for tools, copy settings from a template
  or another person, and an "In short" plain-language summary.
- Saved as `brand_doc_access` {BRAND: {TYPE: level}} on the account
  (`accounts.normalize_brand_doc_access`). Sololuce Datasheets (CAT) only
  count in the SOLOLUCE column. `brand_lock` and `doc_access` are derived
  from the grid (`_legacy_from_grid`: brands with anything but Datasheets
  open, most open level per type) so older PCs keep working. Accounts
  without the grid get one built from brand_lock + doc_access.
- `doc_access_level(dtype, brand=None)` checks the grid for the brand this
  PC is on (`current_brand()`); the frontend's `docAccessLevel()` does the
  same with `BRAND`, and re-applies on brand switch.

## Keep Cloudflare R2 light (2026-12-17)
- Backups: R2 keeps only the LATEST backup of each PC. After a new backup
  uploads, `backup._drop_older_cloud_backups()` deletes that PC's older ones
  (other PCs' backups are untouched; each holds its own ledger). Older
  backups stay on the PC in `_backups/` (LOCAL_KEEP = 14). KEEP_DAYS is gone.
- `photo_store.get_usage()["bytes_used"]` is now the WHOLE bucket (the free
  10 GB counts everything), so the photo-upload guard checks the real total;
  `count`/`photo_bytes` are the photo library alone.
- Admin Tools > Safety > Cloud Storage (`/api/admin/storage`,
  `photo_store.get_bucket_breakdown()`): total vs 10 GB and a per-area table
  (photos, documents, backups, drafts, settings, logs, Recycle Bin).
- R2 free tier (checked 2026-12-17): 10 GB-month storage, 1M Class A
  (PUT/LIST/COPY), 10M Class B (GET/HEAD) per month, deletes and egress free.

## "Generated" state on the Build preview (2026-12-17)

- Edy picked design A (mockups in project files `generated-state/`): after
  any successful `generate()` (every Build type: Quotation, Tax/Proforma
  Invoice, DO, PO, Datasheet, Expense, ...), `showGenDone()` shows
  `#gendone` over the preview: frosted dim + blur, green check in a green
  ring, "<Type> generated", number · company · saved as, and two buttons.
- **Continue on this file** just hides it (`EDITING` stays, so the next
  Generate updates the same file as before). **+ New file** runs
  `startNewDocument()`; in the full-window editor it closes the editor and
  lands on Build with a blank document of the same type.
- It lives in `.pvstage` (a wrapper around `#previewbox`) so it stays put
  while pages scroll. `hideGenDone()` runs on any input in the form,
  `schedulePreview()`, `setType()`, `restoreActiveTabIntoForm()` (tab
  switch) and `enterDocEditMode()`.
- Drafts need nothing extra: `generate()` already deletes the draft and
  sets `CLEAN_SIG`, and New file clears `EDITING`/`EDITING_DRAFT`.
- The Sample DO tool is not covered: after generating it already switches
  to the tracker list, so there is no preview left to mark.
- **+ New file closes the generated document's tab** (Edy, 2026-12-18):
  it used to blank the form but leave the tab named after the old client.
  `genDoneNew()` → `goToBlankDocTab(true)`: the active tab is dropped and
  an already-open blank tab is reused, or it is replaced in place by a
  blank one. From the full-window editor it reuses a blank tab instead of
  adding another. `autosaveDraft` no longer writes into a Build tab while
  `EDIT_MODE` is on (that is how the edited document's name ended up on a
  Build tab).

## Sales Performance (was "Quote to Order"): conversion per person and company (2026-12-17)

- Renamed on Edy's request the same day: page/rail/tile/People label say
  **Sales Performance**, icon is a trending-up line (was a funnel). The
  internal key stays `conversion` (`#v-conversion`, `/api/conversion`).

- Edy picked layout A (mockups in project files `conversion/`). New rail
  entry and Menu tile **Sales Performance** (`#v-conversion`, `loadConversion`/
  `renderConversion`). It's a table per person (or per company, using the
  "By company" switch) with Quotations, Quoted, **LPO Received** (Edy's
  name for the column), Completed, % and a bar. Click a row to see its
  companies (or people), then click again to see the quotations. Period
  filter (month/quarter/year/all, by quotation date) and a company filter.
- `GET /api/conversion` → `_conversion_rows(brand)`: one row per QTN2
  (latest revision via `_rev_group_key`), value = items after discount,
  **before VAT** (`_net_value`), converted to AED with `FX_TO_AED` (USD
  3.6725; override per code in admin rules `fx_to_aed`). Person = the
  quotation's `generated_by` (earliest revision that has one). Legacy
  Excel QTNs aren't counted (no author).
- State: `meta.order` (`.meta.json`, newest `at` across all revisions) set
  from All Docs' **Order ▾** button on QTN2 rows (`openOrderMenu`,
  `POST /api/doc-order-status`: quoted/ordered/completed/lost + LPO number
  + order value in the quotation's currency; needs Add new, and your own
  quotation unless you have Full). It's uploaded to R2 like exp_status
  (`order_history` makes the size change for the sync). With no mark, QTN2
  status **Approved** counts as ordered at the quotation value. A Tax
  Invoice xlsx whose Order Number (`qtn_number`, J5) is the quotation number
  makes it Completed at the invoiced net value (`_inv_link`, cached by
  mtime). Lost is never auto-completed.
- Access: tool key `conversion` in `BLOCKABLE_TOOLS` ("Can open Quote to
  Order" in People). Admins see everyone. Anyone else sees their own figures
  plus the people ticked under "Sales Performance: whose figures they can see"
  in People (`conversion_sees`, lowercase usernames on the account, synced
  into the session like max_discount). Quotations are also filtered by
  own_only.
- **Completed needs a signed DO** (Edy, 2026-12-17). A Tax Invoice with the
  quotation's number in Order Number makes it **Invoiced** (counts in LPO
  Received, not Completed). It becomes **Completed** once every linked
  invoice has a signed DO: All Docs → invoice row → "Attach Signed DO"
  (`openSdoMenu`, `POST /api/doc-signed-do`, `/open-signed-do`). The file
  goes to the brand's `SCANNED_DO` folder as `<BRAND>-SIGNED-DO-<inv no>-…`
  (hidden from All Docs, reached through the invoice) and the invoice meta
  gets `signed_do` (+ `signed_do_history`). A Submissions scanned DO for
  that invoice number counts too. Completed = signed invoices' value
  (partial deliveries count partly). "Completed" can no longer be picked in
  Order ▾ (`ORDER_MARKABLE`); old manual Completed marks read as Ordered.

## All Docs rows: job tracker on click + invoice payment (2026-12-17)

Edy picked option C (mockups in project files `alldocs-rows/`).
- **Row**: chevron, type pill, number, name, a job chip (`JOB_CHIP`,
  `r.job.state` from `/api/index`), Print, **Open with ▾** (PDF reader /
  Excel / Word, `openOpenWithMenu`), a download icon button (`DL_ICON_SVG`,
  tray + arrow, always a menu: `openDlMenu`), Edit always far right. The
  separate PDF/Excel/Word buttons are gone.
- **Click a row** (`toggleRowJob`, `JOB_OPEN`) to open `.jobpanel` under it:
  the job tracker from `GET /api/doc-job?rel=` (Quotation → LPO Received →
  Invoiced → Signed DO → Paid, `_job_steps`; works from QTN2, INV, DO via
  Submissions, PI sidecar `qtn_number`, RV/CN via their invoice number) and
  the buttons that used to crowd the row: Signed DO, Payment ▾ (INV),
  Order ▾ (QTN2), Set Status ▾ (EXP), **RV ▾** (was "Revisions"), Family,
  **Create next ▾** (was "Generate": makes the next document in the chain).
- **Invoice payment** (`PAYMENT_STATES` pending/partial/paid,
  `_inv_payment`): a status set by hand (`POST /api/doc-payment-status`,
  meta `payment` + `payment_history`, synced via R2) wins; otherwise
  Payment Receipts whose sidecar `invoice_number` matches decide it (sum vs
  the invoice's gross total, `_rv_paid_by_invoice`); otherwise the Statement
  of Account Paid tick. Statement's mark-paid also writes the invoice meta,
  and a hand-set status updates this PC's ledger.
- `_job_index(brand)` (replaces the body of `_conversion_rows`) returns the
  Sales Performance rows plus every app-made invoice (quotation link,
  signed, payment, AED values). Quotation state `paid` = every linked
  invoice signed and paid. Sales Performance has a **Paid** column
  (`paid_aed`, partial payments count pro rata, % of Completed).

## Revision labels never repeat (2026-12-17)

- Edy saw QTN 30763 list R0, R0, R1, R1, R2, R2, R3, R4. Saving the same
  number + Rev under another file name (other date/project) with no
  `replace` (Build form after Generate: `EDITING` stayed null for PDF-only
  types since `r.xlsx` is empty; resumed drafts) left two files with one Rev.
- `_rev_label_taken()` in `/api/generate`: if that Rev already exists as a
  different file (not the one being replaced, not the same file name), the
  save becomes latest+1 (`new_revision`), old files kept. `generate()` keeps
  `EDITING=r.xlsx||r.rel` and shows the bumped Rev in `#h-rev`.


## Create next opens a filled form; files attached to a quotation (2026-12-17)

Edy picked option A (mockups in project files `create-next/`).
- **Create next ▾** on a Quotation (QTN2/legacy QTN) offers Delivery Order /
  Tax Invoice / Proforma Invoice; on a PI: DO / Tax Invoice; on a DO: Tax
  Invoice. Each opens the normal Build form (`openNextFromDoc`) in a new
  tab, filled from the source: items (HTML descriptions turned to plain
  text, DO gets LPO Qty = Delivered = quoted qty), client, attn/address/
  PO Box/City/Country, project, LPO (from the quotation's Order mark),
  Order Number, discount/VAT/currency. Nothing is generated until Generate.
  RV/CN on invoice rows still generate straight away as before.
- `FROM_QTN` ({rel, number, company, src}) rides in the tab data and is sent
  as `data.from_qtn`. The banner `#fromqtnbanner` says where it came from;
  client/company, Attn, Address, PO Box, City, Country, Client picker,
  Project, Order Number and LPO are locked (`applyFromQtnLock`,
  `FROMQTN_LOCK_IDS`); items, quantities and descriptions stay editable.
  "Unlock details" lifts the lock for that document.
- `/api/generate` with `from_qtn` (DO/INV/PI) links the saved file to the
  quotation via `_link_doc_to_qtn`: the document's `.meta.json` gets
  `linked_qtn`, the quotation's gets `links` (+ histories, both uploaded).
- **Files in this job**: the quotation's row panel lists every DO / Tax
  Invoice / Proforma that belongs to it (`_job_docs`, returned as `docs` by
  `/api/doc-job`): linked ones, PIs with its `qtn_number`, DOs from
  Submissions, and invoices whose Order Number is the quotation's.
  "+ Attach existing DO / Invoice" (`#linkpicker`) links any existing file
  (`POST /api/doc-link {qtn_rel, rel, remove?, move?}`; a file already on
  another quotation asks to move it). Linked files have a two-click ✕.
- A linked invoice counts for that quotation in `_job_index` (its
  `linked_qtn` beats the Order Number), so Sales Performance and the job
  tracker follow manual attachments too.

## Sync removes cloud-deleted files; Rev "00" is R0 (2026-12-17)

- Old copies piled up on other PCs (Edy's PC showed QTN 30763 as R0, R0,
  R1, R1, R2, R2 while R2 holds each Rev once): an edit that changes the
  date in the file name deletes the old name in R2, but
  `sync_down_documents` only ever downloaded. Now `_drop_cloud_deleted`
  remembers seen keys in `cloud_documents/_synced_keys.json`; a local file
  whose key was seen before and is gone from a full listing is moved to
  `cloud_documents/_cloud_deleted/<day>/` (kept, not erased). Never-seen
  local files are left alone; nothing moves on an empty listing or when
  more than a quarter of known keys vanish at once.
- `build_filename` writes Rev as an integer, so a typed "00" saves as R0.

## Statement of Account per project + payment terms (2026-12-18)

Edy picked option C (mockups in project files `statement/`).
- **Payment terms**: clients take 30/40/60 days to pay. An invoice's terms
  come from, in order: the invoice's own meta `pay_terms {days}` (set on the
  Tax Invoice form, `#inv-terms-wrap`/`INV_TERMS` → `data.payment_terms`,
  written by `/api/generate` via `_set_inv_pay_terms`; or All Docs job panel
  **Terms ▾** → `POST /api/doc-payment-terms`), else the client's
  `credit_days` (Clients editor "Payment terms", stored on the client record
  and as column 17 of the clients workbook; a save without the key keeps the
  old value), else `DEFAULT_CREDIT_DAYS` (30). `_inv_due` adds `due`
  {days, source, client_days, due, left} to every invoice in `_job_index`,
  and `/api/index` returns it as `r.due`. `/api/doc` returns
  `payment_terms` so Edit restores it.
- **All Docs**: unpaid invoices show a `.duebar` ("day 28 of 60" + due date,
  amber in the last 7 days, red "N days late"); the plain "Payment pending"
  chip is hidden when the bar shows.
- **Client Statement of Account** (reworked the same day after Edy's
  feedback: a statement is per CLIENT, the thing we send so they know what
  they owe; option C of a second round, modelled on Zoho Books / Xero
  activity + QuickBooks open-item statements). Statement page (rail
  "Statement") now opens on a **Client balances** tab (the old figures are
  the **Income** tab): `GET /api/client-balances` lists every client with
  app-made Tax Invoices, unpaid/overdue counts and what they owe (AED).
  Below it the statement itself: client, project (All or one), From/To,
  Everything / Unpaid only, a live preview (the real PDF rendered to PNGs:
  `POST /api/statement-of-account` without `save` →
  `/statement-preview?n=`), and Save PDF (`save:true`, written to
  `DATA_BASE/_statements/<BRAND>/` and opened). Also reached from a client
  card's **Statement** button in Clients and Create next ▾ on a Tax Invoice
  (`openStatementFor`). Server: `_soa_invoices` (client match via
  `price_match.same_company`, own_only respected), `_soa_transactions`
  (invoices, RV receipts, CN credits, hand-set payment marks),
  `_soa_build` (opening balance before From, running balance, per-invoice
  balance and ageing as of To). PDF (`statement.html`,
  `render_statement_pdf`): account summary box, account activity with
  running balance, Still to pay (grouped by project when there are
  several), ageing (not due / 1-30 / 31-60 / 61-90 / 90+), Balance Due,
  bank. Unpaid only drops the activity table. Currency: one currency for
  all of a client's invoices prints in that currency; mixed currencies are
  converted to AED (`_fx_to_aed`) and marked "(converted)". The Income
  tab's ledger (`/api/finance/ledger`) now converts non-AED invoices to AED
  too (original in `total_orig`); it used to add USD/EUR as if AED.
- **All Docs tabs Samples + Statement of Account** (Edy, same day).
  Samples = DO rows with `r.sample` (Sample DOs). Statement of Account
  lists the statements saved with Save PDF (`GET /api/statements`, files
  in `DATA_BASE/_statements/<BRAND>/`, this PC only, not synced), click to
  open in the PDF reader (`/api/statement-open`), "New for this client",
  two-click Delete (`/api/statement-delete`, needs Full on INV), and
  "+ New statement". Tab access follows DO / INV (`allDocsTabDocType`).
- **Send to client by WhatsApp, WeChat or Outlook** (Edy, 2026-12-18,
  designs A + C; WeChat added for orders to suppliers). Every All Docs row
  with a PDF has **Send ▾** (`openSendMenu` → `#sendmenu`): one click on
  the client's saved contact (client record phone/email, several numbers
  split on `,;/`) plus extra contacts saved from the menu (client record
  `send_contacts`, kept by `/api/clients` saves). `GET /api/send-info`
  gives contacts, ready messages (templates in cfg `send_templates`,
  defaults `SEND_DEFAULT_TEMPLATES`), history and follow-up.
  `POST /api/send-doc` copies the PDF to `DATA_BASE/_send_cache/` with a
  friendly name, then: **WhatsApp** = PDF on the Windows clipboard as a
  file (CF_HDROP, `_clipboard_set_file`) + `whatsapp://send?phone=&text=`
  (WhatsApp Desktop), falling back to WhatsApp Web + Explorer /select.
  Click-to-chat links cannot carry files, hence the clipboard. Phones are
  normalised to 971 by default (`_send_norm_phone`, cfg
  `send_country_code`). **WeChat** = clipboard + start WeChat/Weixin.exe
  (no link opens a given chat). **Email** = Classic Outlook via COM
  (`_outlook_classic_draft`, draft displayed so the signature is kept),
  else a draft `.eml` with `X-Unsent: 1` opened by the default mail app
  (New Outlook has no COM). Settings > **Sending** (admin): email app
  auto/outlook/eml, follow-up days, ready messages. Each send is logged in
  the doc's `.meta.json` `sends` (uploaded to R2); `/api/send-undo` drops
  the newest (Undo on the note bar). Quotations get `follow_up` (sent +
  N days, `/api/doc-followup` to change/clear). Shown as: row chip
  Sent Xd ago / Follow up / Not sent (docs from 2026-12-18 on), tracker
  step "Sent to client" (`_job_steps`, `last_sent` on `_job_index` rows),
  `#sendpanel` history drawer, All Docs "Sending:" filter chips (Not sent
  yet / Sent, waiting for reply / Follow-up due), and "Follow-ups due" on
  Home (`/api/followups-due`).

## Sync never overwrites a newer local file (2026-12-18)

Lea's quotation 30770: the PDF showed prices but Edit showed none. The
30s document sync (`photo_store.sync_down_documents`) re-downloaded any
file whose size differed from the cloud copy, so right after a Generate,
while the big `.json` sidecar was still uploading (or after its upload
failed), it put the OLD cloud sidecar back over the new one and the retry
then spread that old copy to every PC. The PDF uploads first and usually
survived. Now the sync skips a local file that is being uploaded or whose
upload failed (`photo_store._LOCAL_BUSY`, plus the app's retry queue via
`skip=`), or that was written on this PC in the last 3 minutes. Downloads
take the cloud's LastModified as their mtime so they don't count as local
edits. Documents already damaged this way need their prices typed again
(or their sidecar rebuilt from the PDF).

## Sidebar folds away after a menu click (2026-12-18)

- Edy: the left bar stayed open after picking a menu until you clicked an
  empty part of the page. Cause: `.rail:focus-within` matched the clicked
  nav button, which keeps focus. Expansion now uses `:has(:focus-visible)`
  (keyboard only), and a mouse click on a `.nav` adds `.navpicked`
  (`initRailAutoClose`), which turns hover expansion off until the pointer
  leaves the rail. A manual pin (dragged open) and the brand popup's
  `.pinned` still keep it open.
## Fixed: wrong profile's header in the preview on startup (2026-12-18)

- The JS `BRAND` starts as `'ARTEMIS'` and only becomes the real profile when
  `/api/brands` answers. `bootApp()` ran `setType('QTN2')` (which renders a
  preview with `data.brand=BRAND`) in parallel with `loadBrands()`, so on
  Sololuce/ADS/Watt the first preview was often drawn in Artemis's format
  and stayed on screen. Reproduced headless: old code sent `brand: ARTEMIS`
  on a SOLOLUCE start.
- Now `bootApp()` waits for `loadBrands()` before `setType('QTN2')`;
  `loadBrands()` clears the preview cache and re-renders when the brand
  changed; `runPreviewNow()` drops a render whose brand no longer matches
  `BRAND` and queues a new one.

## No data lost on Generate or Edit, every format (2026-12-18)

Edy: "no price, quantity or any other information may ever disappear in
any format, on generate or on Edit." Every editable format was generated
with full data in a headless browser, opened with Edit after a page
reload, saved again and reopened (form data compared field by field, PDF
text checked for every price/quantity): Quotation, Purchase Order, PO
Item List, Tax Invoice, Delivery Order, Sample DO, Expense Report,
Datasheet. What was lost, and the fixes:

- **Tax Invoice / Delivery Order Edit read only the Excel cells.** The DO
  sheet has no unit column (MTR came back as PCS) and no notes cell read
  back (Notes vanished), a blank Prev. Delivery came back as 3 from the
  template, and the separate Attn / PO Box / City / Country boxes were
  merged into Address. `engine.generate()` now saves the exact form data
  as a `.json` sidecar next to the xlsx with `_xlsx_sha1`.
  `app._merge_xlsx_sidecar` (in `/api/doc`) returns the sidecar while the
  fingerprint matches; if the xlsx was changed since (Excel, sync), the
  cells win and only notes, the customer boxes (when the block is
  unchanged) and DO units by row are carried over. Older files with no
  sidecar open as before. The sidecar uploads/syncs like the PDF types'.
- **Address lines glued together** on INV/DO ("Mr. LeaUnit 608"):
  `customerBlockForXlsx` used `textContent`. Now `richPlainLines()` keeps
  `<br>`/`<div>` breaks. `collectDocData` also sends `customer_attn`,
  `customer_address_raw`, `customer_po_box`, `customer_city`,
  `customer_country` for INV/DO, and `populateGenericDocForm` restores them.
- **A line item with a price/qty but no description was dropped silently**
  (`items.filter(x=>x.description)`). `collectDocData` keeps any row with
  content (`itemHasContent`), and `generate()` refuses rows without a
  description with a message naming the row.
- **Stale edit data warning (QTN 30770 class)**: PDF-only types save
  `_pdf_sha1` in the sidecar. If the PDF and its sidecar come from
  different saves, `/api/doc` sets `stale_warning` and the Edit banner
  says to check against the PDF before saving. The datasheet re-render
  refreshes the fingerprint.
- **Same-size edits never reached other PCs**: the document sync skipped
  any file with the cloud's size. A same-size cloud copy saved >5 min
  after the local one is now compared by ETag (MD5) and downloaded when
  different (`photo_store._cloud_is_newer`); equal content only gets its
  mtime moved, no download.
- Expense markdown no longer crashes Generate on an amount like "1,250.50".
- Not changed: the Delivery Order PDF has no Unit column (it never had;
  the unit is kept in the data now). Proforma / Payment Receipt / Credit
  Note have no Edit form, so All Docs only previews them.

## Delivery Order: Unit column (2026-12-18, option A)

- Edy picked option A (mockups in project files `do-unit/`): the DO PDF
  and Excel copy show a **Unit** column (PCS / MTR / ROLLS...) between Item
  Description and LPO Qty. The PDF footer "Quantities in PCS unless
  otherwise stated." is gone.
- Excel: `engine._add_do_unit_column` turns the template's merged H:I
  Delivered header into F Unit / G LPO Quantity / H Previous Delivery /
  I Delivered (same total width). Qty cells use "General" so 7.5 MTR no
  longer shows as 8. `read_full_record` reads `DO_ITEM_COLS_UNIT` when F15
  says "Unit", the old layout otherwise.
- Existing DOs: `rerender_all_delivery_orders` rebuilds only DOs whose
  sidecar `_xlsx_sha1` still matches the xlsx (their unit is known),
  backing the originals up in `DATA_BASE/_do_backups/<time>/`. It runs once
  per release bump of `DO_LAYOUT_VERSION` (R2 marker
  `system/do_layout_version.json`, same claim pattern as datasheets).
  Older DOs never stored a unit, so they keep their old look instead of a
  guessed PCS. Sample DOs keep their sample layout.

## Every profile prints its own logo (2026-12-18)

- Edy saw the Artemis Group logo on the Sololuce datasheet preview. Cause:
  `/api/preview-draft` rendered a datasheet with the open profile's brand
  (Generate already forced SOLOLUCE), so on Artemis the preview showed the
  Artemis logo. Datasheet preview and `render_datasheet_pdf` now always use
  SOLOLUCE.
- Same root problem on business documents: `brand_doc_style` only set
  `logo_src` for ADS, so Quotation, Tax Invoice, DO, Proforma, Receipt,
  Credit Note, PO, Item List and Statement on the Sololuce and Watt profiles
  fell back to `render_pdf`'s Artemis logo. Now `doc_logo_data_uri(brand)` /
  `doc_logo_path(brand)` give each brand its own (Artemis keeps
  `static/doc_html/artemis-logo.png`, others `static/logos/<brand>.png`,
  never an Artemis fallback). The Item List Excel copy uses it too.
- Company details (Edy, 2026-12-19): Sololuce and Watt print their own name
  ("Sololuce Lightings" + website, "Watt Electricals L.L.C"); their P.O.
  Box, phone, TRN and bank are not known yet, so those lines and the bank
  block are hidden. `company_info` / `bank_info` never fall back to
  Artemis's details (an unknown brand gets its name only and no bank). The INV/DO Excel templates hold
  the Artemis logo as a page-header picture (`&G`) for every brand, but
  openpyxl drops it on save, so generated Excel copies have no logo at all.
## Universal ribbon (2026-12-19)

Edy picked an Office-style ribbon (mockups in project files `po-slider/`,
plan in `po-slider/universal/ribbon-plan.md`).
- Document screens: `#ribbon` is the first child of `#v-build` (above the doc
  tab strip, so ribbon + tabs stay pinned while `.left`/preview scroll).
  Groups: **Format** first in amber (`#rib-fmt`: PO / Item List,
  Tax Invoice / Proforma, else the doc name), File (New, Drafts, Print,
  Import PDF for CAT), Status (QTN2/PO pill; click slides down the progress
  track `#ribpop-status`, None as a small button), Details, Generate.
  `ribSync()` (called from setType, applyPoModeUI, applyInvKindUI,
  setQtn2Status, schedulePreview and any input in a pop-out) shows only the
  buttons whose card applies to the current type.
- Details pop-outs: `ribInit()` MOVES `discvat-card`, `inv-terms-wrap`,
  `qtn2-terms-card`, `po-terms-card`, `notes-card`, `cat-sec-family` into
  `.ribpop` containers once at start-up, so ids/handlers/restore code are
  unchanged. `pvCandidates` includes pop-out fields and `pvFocusField`
  opens the pop-out first (`ribReveal`). `.ribpop` is z-index 246 (above
  `#editmodal`).
- `#modebar`, `#qtn2-statusseg-top`, `#po-mode-card`, `#inv-kind-card` stay
  in the DOM (their logic still runs) but are hidden by CSS. The bar's
  Print button is hidden; Print is in the ribbon. The bottom Save as Draft /
  Generate row is kept.
- Edit mode: `enterDocEditMode` moves `#ribbon` into `#editmodalbody`
  (`.hasribbon` makes it a flex column), `exitEditMode` puts it back before
  `#doctabstrip`. New/Drafts hide in edit mode.
- Tab strip: tabs hang from the ribbon, double line under the strip.
- All Docs / Clients: `ribInitLists()` moves `#alldocstypeseg` + the filter
  bar (and `#clientgroupseg` + the clients filter bar) into `.listribbon`
  bars pinned under the title bar; `view()` shows the right one
  (`ribShowList`). Samples, Statement, Sales Performance, Settings and the
  Recycle Bin don't have a ribbon yet.

## Spell check, Grammarly-style (2026-12-19)

Edy picked mockups A + B (`/mnt/project-files/spell-check/`).
- `spell.py`: offline. Word list = pyspellchecker's English frequency
  dictionary vendored as `static/spell/en.json.gz` (MIT, licence beside it),
  plus `TRADE_WORDS` (lighting/UAE/trade words, ranked high so "dimable" ->
  "dimmable"), British spellings derived from American ones (`_british_ok`),
  and this PC's "Add to dictionary" words (`DATA_BASE/spell_dictionary.json`).
  A word is reported only when unknown AND it has a close fix; Capitalised /
  ALL-CAPS words only for one-letter slips (keeps names like Rashid quiet).
  `POST /api/spell-check {words}` -> `{flagged:{word:[fixes]}}`,
  `POST /api/spell-dictionary {add|remove}`.
- Front end (`SP`, `spScan` ... at the end of the page script): every visible
  richbox / textarea / text input (`spEligible` skips search, numbers, codes,
  phone, email...) is checked every 1.5s and on input; words are asked about
  once (`SP.cache`). Words with digits, short ALL-CAPS codes, camelCase, and
  words found in client/attn/project/product names are skipped.
- Underlines: richboxes use the CSS Highlight API (`::highlight(sp-bad)`), so
  their saved HTML never gets markup. Inputs/textareas get a see-through
  `.sp-mirror` div inserted right after them (absolute, same containing block,
  copies font/padding, follows scroll) that only draws the wavy line.
- Click a flagged word -> `.sp-card` with fixes / Ignore (this session) /
  Add to dictionary. Ribbon Review > Spelling (count badge) opens `.sp-panel`
  with every mistake in the Build form, Fix all, Turn off
  (`localStorage cs_spell_off`). A fix in the focused box uses
  `execCommand('insertText')` so Ctrl+Z works; otherwise it edits the text and
  fires `input` so `upd()`/`schedulePreview()` see it.
- Don't name a class `.main` (the app's layout uses it): the green fix button
  is `.sp-go`.
- "Luminare Efficacy" was a typo in the datasheet spec label (found by the
  spell check). Default label is now "Luminaire Efficacy"; `fix_typos` also
  corrects Luminare -> Luminaire (CAT_LAYOUT_VERSION 18 re-renders and
  rewrites every datasheet). The spec KEY stays `luminareefficacy`: both
  spellings normalise to it (`_norm_label_key`, `_norm_spec_label`, JS
  `normSpecLabel`), so presets, lm/W suffix, history and the Lumen
  calculation keep working.

## Live preview updates in place (2026-12-19)

Edy: every preview update dimmed the pages for a moment, rebuilt them "like
a web page" and threw a zoomed/scrolled view back to the top. Now
`runPreviewNow` no longer dims (`.pv-loading` CSS removed), and
`showPreviewPages` calls `pvSmoothRender` whenever pages are already on
screen: it loads every new page into off-screen `Image` objects first
(`/draft-preview` is no-store, so the loaded Image objects themselves are
put into the page by `pvPutPreloaded`, never re-fetched), then rebuilds the
pages in one step and restores `#previewbox` scrollTop/scrollLeft. A newer
update cancels an older one (`pvSwapToken`); if the tool changed meanwhile
the panel is flagged `needsRender`. `.pvpage` has
`aspect-ratio:auto 210/297` so a page never collapses to 0 height while
loading. Zoom, Single/Double and Fit still render directly.

## Datasheet: Power ⇄ Lamp switch, surface mounted drops Cut Out (2026-12-21)

- Some fittings are only a frame holding a replaceable GU10/MR16 lamp, so
  they have no wattage. The Power row in Technical Specifications has a
  **Power | Lamp** switch (`catSpecLampSwitchHtml`/`setCatSpecLamp`); each
  side keeps its own values. Any spec label starting with "Lamp" or "Bulb"
  counts (`isCatOrdLampColumn`, `html_engine.is_lamp_label`).
- With a Lamp spec, `syncCatSpecRules()` renames the Ordering Table's Power
  column to the spec's label and fills it from the spec values; it becomes a
  shared merged column like CCT (read-only in "Same for every row"), and the
  Lumen column is taken out. When every Mounting Type value is surface
  mounted, the Cut Out column is taken out. Taken-out columns and the Power
  wattages are kept in `CAT_ORD_PARKED` (saved as `ordering_parked`), so
  switching back restores them.
- `html_engine.apply_spec_rules` applies the same rules at print time (and in
  the line-item Product Builder), so older sidecars re-render correctly.
  `CAT_LAYOUT_VERSION` 19.

## Datasheet pins: no lost pins, pin on every spec value (2026-12-22)

- Edy: a pinned value sometimes was not there on the next datasheet. Causes,
  all fixed: (1) `catHistView`/`catSpecHistView` only filtered this PC's own
  lists, so a pinned value that was never typed here (imported, from an older
  datasheet, or a wattage pushed out by the 5-custom cap) was hidden; pinned
  values are now added like family values. (2) Clicking the pin while still
  typing pinned the old text or did nothing, because leaving the box redraws
  the row; `toggleCatPin` now reads the box itself (`catPinTypedFull` adds the
  unit). (3) Overlapping saves of config.json overwrote each other.
- config.json: `CFG_LOCK`; `load_cfg()` returns a `_Cfg` that remembers the
  file text it came from, and `save_cfg()` keeps the disk's value for every
  top-level key the caller did not change, then swaps the file in one step.
  Two routes changing the SAME key still need `with CFG_LOCK:` around
  load + save (see `api_cat_pinned_toggle`).
- Technical Specifications show the pin on every value, built-in ones too;
  pinned values lead the dropdown under "Pinned". `catSpecKey(label)` is the
  list key (all Lamp/Bulb labels share `lamp`). Pins are per install.

## Datasheet: N/A specifications (2026-12-22, layout v20)

- Some products are only a frame. Each Technical Specifications row has an
  **N/A** button (`setCatSpecNA`): "N/A" becomes its one value and the old
  values wait in `CAT_ORD_PARKED['na:<key>']`, so switching off restores them.
  Typing "n/a" does the same (`catIsNA`, `html_engine.is_na`).
- N/A rows print faded grey (Edy picked it over plain N/A and hiding the row).
- Power (or Lamp) N/A takes the Power and Lumen columns out of the Ordering
  Table, Efficacy N/A takes out Lumen: `syncCatSpecRules` in the editor,
  `apply_spec_rules` at print time. The Product Builder skips N/A specs.

## Datasheet: repeated Model No. warning (2026-12-22)

- `/api/cat-modelno-used` lists the Model No. codes of every saved datasheet
  (from the sidecars, cached by file time). `catModelNoUsedOn(code)` compares
  without case or spaces; files of the same product name, and the file being
  edited, never count.
- Edy picked both warnings: a red line under the Model No. box naming the
  other datasheet, and `#catmodelnomodal` on Generate (Go Back / Generate
  Anyway). It does not ask again for codes the open file was saved with.

## Datasheet: LED Layout column, rows × per row (2026-12-22)

- Edy: the crafting table should say how many LEDs ("eyes") each wattage/size
  has and in which form, for any product, with no drawings. Edy picked
  "rows × columns" over a worded LED Qty column and a line under the size.
- Optional Ordering Table column (+ Add Field > LED Layout, placed after
  Power). Two boxes per row, saved as `"2×2\n4 LEDs"`; the count is computed.
  Rows left empty (round or loose shapes) saves only `"12 LEDs"`.
- What is counted is the header's word: LED / Eye / Head / Module
  (`CAT_LAYOUT_WORDS`, "Head Layout" → "4 Heads"). `syncCatOrdLayoutCols`
  rewrites every row when it changes. `html_engine.drop_empty_layout` repeats
  the word list and leaves out a column nobody filled in.
- Off in the Ordering Code by default. The Product Builder adds the count to
  the details line; a blank row does not inherit the row above.
- Datasheets without the column render the same, so no `CAT_LAYOUT_VERSION`
  bump.

## No space before a unit the software adds (2026-12-22, layout v21)

- Edy: a typed beam angle printed "12 °" next to the preset "38°", and the
  same happened everywhere the app adds a symbol. Units now touch the number:
  12°, 2700K, 49*49mm, 500lm, 100lm/W, 50,000Hrs, ±45°C, 9W.
- `catTidyUnits` / `html_engine.tidy_units`, only on columns and specs whose
  unit the app adds (`CAT_UNIT_KEYS` / `_UNIT_KEYS`, plus Size); free text
  such as Driver, Options or the description is left alone. Applied when
  typing, when a datasheet is opened, on Generate, at render, in the bulk
  re-render (saved data too, `clean_datasheet`), to the saved dropdown lists
  and pins (`load_cfg`), family history and the Product Builder.
- Line items follow it: `pbDim` writes "SIZE: 90*70mm" (was "90*70 mm").
- "55°C °C" (unit typed and added again) prints once.
- Drafts too: `clean_saved_datasheet_drafts()` runs at every start and cleans
  the saved datasheet drafts, except one saved in the last 10 minutes (likely
  open in a window; the form cleans it when it's opened). "±N/A °C" is "N/A".
- Faster bulk update (Edy, 2026-12-22: "everything to be more fast"):
  `rerender_all_datasheets` uploads 4 datasheets at once beside the PDF work
  instead of one after the other. Files waiting for their upload are marked
  busy so the sync leaves them alone; `_client()` is locked for threads.

## Ambient Temperature: From – to (2026-12-22)

The value dropdown has "From – to…" next to "Custom…": two boxes, printed as
"-20°C ~ +50°C" with no ± (`catAmbRange` / `catAmbText` / `catAmbParts` in
app.py). A range typed into the ± box prints the same way. Old values such as
"±-20˚C ~ +50°C" open in the two boxes.

- Edy, 2026-12-23 (layout v26): the two are joined by " ~ " (was " to ").
  `catTidyUnits` / `html_engine.tidy_units` also rewrite saved ranges, so
  existing datasheets, drafts, dropdown lists and pins follow it.

## Starting up: the picture first (Edy, 2026-12-22)
- Nothing that waits (cloud, network, big files) may run at import time in app.py: it delays the loading screen. Put cloud pulls in `_startup_pulls()`; the server starts only once `STARTUP_READY` is set, so the loading screen covers them.
- Order: the .exe shows `static/splash/boot.png` (`--splash` in build.bat) -> `loading.html` window -> main window. If loading.html changes, take a new 342x342 screenshot of it as boot.png.
- The Recycle Bin list (can be 30 MB) loads in the background and only when its MD5 differs from the cloud ETag. `load_trash()` waits for the first pull (`_TRASH_READY`), so an old list is never saved over a newer one.

## Drafts and tabs: one client's details landing in another's draft (2026-12-22)

- Suraj's QTN 0013 came back with a client name nobody typed. The 5s autosave
  answered after the tab had changed or closed and wrote its document and
  draft id into the tab now showing; the next save then overwrote the wrong
  draft. Rules now:
  - `FORM_SEQ` goes up whenever the form shows a different document. Anything
    that awaits and then touches `EDITING`, `EDITING_DRAFT` or a tab must
    compare it first (`autosaveDraft`, `generate`).
  - Draft ids are made in the page (`newDraftId()`) before the first save, so
    two saves in flight can't become two drafts.
  - `snapshotActiveTab()` also saves: only the tab on screen gets the 5s save.
  - `closeDocTab` changes the form at once; only the strip waits for the
    animation. Edit from All Docs keeps the open Build tab and restores it.
  - `_drafts_locked` serialises draft writes on the server.

## "&" in a client name grew into "&amp;amp;" (2026-12-22)

- "Ali & Sons" became "Ali &amp; Sons", then "&amp;amp;", one step per tab
  switch or reopen: the rich Company box gave its HTML and took it back as
  text. This, not the draft mix-up above, is what Suraj saw.
- A client name is now plain text everywhere, HTML only when it really has
  formatting. Read and write it with `companyVal`/`setCompanyVal`, show it with
  `plainName()`; never put a rich box's `innerHTML` back through `textContent`.
  `cleanName` (JS) and `engine.clean_name` follow the same rules and also
  repair names already saved wrong: drafts (`load_drafts`), sidecars
  (`read_sidecar`) and client records (`_fill_client_defaults`) heal on read.
- Client records keep Attn/Address as plain text (`richPlainLines` out,
  `setBoxText` in).
- File names used to say "Ali-amp-Sons"; new ones say "Ali--Sons". Old files are
  not renamed, `_label` groups both under one client in All Docs.

## Datasheet: FRAME tab on frame-only lights (2026-12-23, layout v22)

- Edy sketched it and picked it over a text line and a label on the photo: an
  orange tab with FRAME under the header rule, from the divider to the right
  edge (`frame_tab` in `sololuce_datasheet.html`). It is absolutely placed, so
  nothing else on the page moves.
- It prints by itself when the datasheet has a Lamp spec or Power is N/A
  (`html_engine.is_frame_only`, JS `catFrameAuto`). The **Frame only** tick
  under Fit to one page shows that and can be changed by hand. Saved as
  `frame_only`: null follows the specs, true/false is the user's own choice.
- Frame only going on (the tick, Lamp, or Power N/A) marks Lifespan, Light
  Source, Luminaire Efficacy, Power Factor and Ambient Temperature N/A
  (`catFrameSpecsNA`). Not a lock: each can be filled in again. Going off
  restores only the ones it marked (`ordering_parked.frameNA`). It runs on the
  user's click, never when a datasheet is opened.

## Datasheet: shared columns start level with the first row (2026-12-23, layout v23)

- The merged cells (CCT, Beam Angle, Input Voltage, Controls, Finish Options,
  Options, Lamp) had 6px top padding against the row cells' 3px, so they sat
  lower. Keep both top paddings equal. Only the first line lines up with row 1;
  the values below are not matched to rows (Edy).
- The last row has no bottom border of its own: its closing line sits in the
  filler cell under it, so it vanishes when there is no empty area. Before, it
  doubled the table's outside line and looked bold there (Edy, 2026-12-23).
- Header cells carry a 1px `border-right` like the cells below, in soft orange
  (#f19063) so it blends into the header (Edy),
  so each column line is one thickness from top to bottom (Edy, 2026-12-23).
- No word may cross a column line, and the gap beside the line is the same in
  every box (Edy). `fitOrdTable()` in `sololuce_datasheet.html` measures the
  real words before printing and corrects the widths from `build_ordering_table`
  (dragged ones too): borrow room from roomier columns, then shrink the table
  text up to 12%, then wrap after * + / , . Tables that fit are not touched.

## Datasheet: optional shape text under the Model No. (2026-12-23)

- Edy: one table can hold round and box fittings. A **Shape (optional)** box sits next to each
  row's Model No.; pick one or type any word. Empty prints nothing. Edy picked plain grey text.
- Stored as line 2 of the Model No. value (`"SLMAX\nBox"`), so the PDF needed no change.
  Always read the code with `catModelCode()`: the ordering code, dropdown history, pins and the
  repeated Model No. check ignore the shape. A new row copies the code, not the shape.
- The Product Builder shows the shape next to the size, so equal sizes can be told apart.

## Datasheet: standard column widths in the Ordering Table (2026-12-23, layout v24)

- Edy: the columns should follow a template and only move away from it when the content needs it.
  `html_engine.ordering_column_widths` gives px widths (sum `ORD_TABLE_PX`) measured with Gotham's
  own letter widths (`static/fonts/gotham-widths.json`), so the form's width strip matches the PDF.
- Standard width (`ORD_STANDARD_SAMPLES`): Model No., Power, LED Layout, CCT, Beam Angle, Input
  Voltage, Lumen; a longer value widens them. The rest get what their longest value needs plus an
  even share of the free space. A crowded table wraps long values first, then narrows the standard
  columns; `fitOrdTable()` stays as the last safety net (smaller text). Model codes never split.
- Dragged widths are px and count only with `ordering_manual_widths`; widths saved before this date
  were on another scale and are ignored. **Auto Align Columns** clears the dragging. It replaced
  Auto-Fit Columns, Save as Standard and Reset Widths, and `cat_ordering_default_widths` is unused.
- The table follows the typing (Edy, 2026-12-23): `schedulePreview` also refreshes the width strip
  (`refreshCatOrdAutoWidths`, asks the server only when the table changed), and the form's boxes grow with
  their text (`field-sizing:content`), so nothing typed is cut off. No button press needed.
- Lines (Edy, NELO, 2026-12-23, layout v25): every table line, outside and inside, uses `ord_line` in
  `sololuce_datasheet.html`. Three slightly different greys used to look like different thickness. The empty cell
  beside a shared column carries that column's line down to the bottom, so it is never open on one side.

## Datasheet: badges keep their shape, max 10 per line (2026-12-23, layout v27)

- Edy: the DIP Switch badge is a rectangle and must print as one, and a line holds at most 10 badges;
  the 11th starts a second line. `html_engine.badge_layout` splits the rows and gives every badge the
  same height (34px, less when the widest line needs it to fit). The form's own strip uses the same rows.

## Datasheet: badge profiles (2026-12-23)

- Under the Spec Badges title: named sets of badges, shown as buttons with their badge pictures (Edy's
  pick of 3). One click replaces the sheet's badges with the set. "+ Save these badges as a profile"
  makes one from the current badges; the pencil renames or deletes; "Save changes to ..." updates the
  clicked one. Stored per PC in config.json as `cat_badge_profiles` (`[{name, keys}]`).
- Badges from a profile carry `pf` (the Product Type at the click). `recomputeCatAutoBadges` keeps the
  profile's Class / Indoor / Outdoor badges until the Product Type changes, and its IP badge only while
  no IP Rating is typed. The sheet remembers the clicked one as `badge_profile`.

## Enter and Tab go to the next box (2026-12-24)

- Edy wants to fill forms without the mouse. In Build (also Edit mode and the ribbon pop-outs), the Sample
  DO form and the client editor, Enter and Tab go to the next box and Shift+Tab goes back. Buttons, tick
  boxes, read-only boxes and spec names that are already filled ("Power") are skipped.
- Big text boxes (item description, Description, Note, Notes, Address) keep Enter for a new line; Tab or
  Ctrl+Enter moves on. Shift+Enter is always a new line.
- Crafting table: after the last box of a row comes the next row. Tab in the last box of the last line adds
  a new line, only when that line has something in it (line items, expenses, samples, crafting table).
- A box is remembered by its place, not its element (`enterPlace`/`enterKeep`), because leaving a box
  redraws its list, sometimes after a server reply. New forms: add the container to `ENTER_ROOTS`; a box
  that must be skipped gets `data-noenter`.

## Deleting a document that is open in another program (2026-12-24)

- Windows refuses to move a file that is open in a PDF reader (WinError 32), so Edy could not delete TOSCA T.
  `_move_files_to_bin` now copies such a file to the Recycle Bin, and the open one goes on
  `engine.LEFTOVERS` (`DATA_BASE/_open_deleted.json`): hidden from All Docs, numbering and `resolve_rel`,
  and removed within seconds of being closed (`_leftovers_loop`), also after a restart.
- A delete is all or nothing: if any file can't be moved or copied, the others go back.
- Restoring while it is still open keeps the open file. A new file under the same name is never treated as a
  leftover (time and size are compared). Generate's clean-up of a renamed document uses `_remove_doc_file`.

## All Docs: one Sort box, "Latest first" is a plain list (2026-12-24)

- "Newest first" only sorted inside each client folder, so new files sat under old ones. One **Sort** box
  (`#fsort`, `ALLDOCS_SORTS`, `allDocsSortRows`) replaced it and the Folders box. Latest first is one list
  under day headings (Today, Yesterday...), never by client. The others: Oldest, Document date, Created by
  (user), Client A–Z, Client latest first, Document type, Status, Payment due, Highest amount (AED, before
  VAT), Number, Product name. Each tab offers what fits it and remembers its pick; default is Latest first,
  datasheets Category A–Z. Cut documents bring the client headings back, since Paste here needs them.
- "Latest" is `saved_at` in the `.meta.json`, stamped in `_backup_doc_to_cloud_async` on every save by a
  user. The bulk layout refresh does not touch it. Older documents use `generated_at`, then their own date.
- An edit that renames a document keeps its creator. Clone and Move used `splitext`, which put `.meta.json`
  on top of the `.json` form data; both are fixed.

## Check Now shows that it is checking (2026-12-24)

- Edy: Update Center > Check Now looked like nothing happened. `checkUpdatesNow()` shows `#ucnote` at the top
  of the window: "Checking for updates…" with a moving bar (at least 1 s), then the answer for 3.5 s (green =
  latest, amber = new version, red = could not check). The automatic once-a-minute check stays silent.
- Check Now asks GitHub again (`?fresh=1`) instead of reusing the shared answer of up to 50 s ago.
- The notification is liquid glass (Edy): see-through, bright rim, and the SVG filter `#ucglass` bends the background
  at the edges. Its bend map is drawn for 340x70, so change the map when the size changes.

## Datasheet: Series/Category offers every category in use (2026-12-24)

- Edy: categories of existing datasheets were missing from the dropdown. The list (`cat_series_labels`) is saved per
  PC and only grew when someone typed a category on that PC. `_remember_used_series` now adds the category of every
  saved datasheet, whichever PC made it, each time a datasheet form or the Full Catalog Builder opens.
- The same name in other capitals or spacing is not added twice. A category removed in Manage Lists comes back while
  a datasheet still uses it.

## Datasheet: standard Series/Category list (2026-12-24)

- Edy's own list is built in (`CAT_STANDARD_SERIES`: 11 indoor, 18 outdoor) and added once to every PC's list, so one
  removed in Manage Lists stays removed. After adding a name, bump `CAT_STANDARD_SERIES_VERSION` and put the name under
  that version in `CAT_STANDARD_SERIES_ADDED`: PCs that have the list get only that name.
- "Window Lights" (outdoor) was added 2026-12-26: small fixed lights that draw a line or shape on a window frame or wall
  (FINESTRA, ABITO, PUNTO). Edy: they are not accent lights, which are the aimable projectors (ATAR, DARIN, LUISA...).
- "Accent & Effect Lights" became "Accent Lights" on 2026-12-26 (Edy; `ACCENT_OLD`, layout v33). It is replaced wherever it is
  found: the list, drafts at each start, forms when opened (ABITO, FINESTRA and PUNTO go to Window Lights instead). A PC coming from layout v32 redoes only the datasheets that had it.
- The dropdown shows them under Indoor / Outdoor / Striplight / Other, from `cat_series_sections`. Older categories
  without a tag are under Other.
- Names are Edy's final choice: no "Outdoor" in an outdoor name (the section already says it), Strip Lights are
  indoor, Neon Flex and High Bay are outdoor.
- Existing datasheets were renamed once with v1.1.139 (`CAT_SERIES_RENAMES`, `_rename_old_series`, layout v28): Spotlight and
  Projector → Spotlights, Recessed Linear Downlight → Recessed Linear Lights, Linear → Suspended Linear Lights, Flood Light
  Series → Area & Sports Floodlights, FLEXIBLE LED SERIES → Linear Wall Washers – Surface Mounted. Linear Wallwasher Series
  follows the Mounting Type (ground, surface; recessed = Accent Lights). Drafts are renamed once per PC. Form data and
  PDFs are first copied to `_datasheet_backups`. File names keep the old category until the next Generate, so All Docs shows
  the saved category, not the one in the file name.

## Datasheet: Model No. always in capitals (2026-12-24, layout v29)

- Edy: the crafting table's Model No. is always capitals. The box capitalises while typing; `catModelCode` (JS) and
  `html_engine.model_no_caps` do the same for picks, presets, pins, history, old datasheets and drafts, and the Model No. part
  of the Ordering Code Example. The optional shape text (line 2, "Box") stays as typed.

## Datasheet: option groups in the Options column (2026-12-24)

- Edy: an option can be a category with several values (Reflector: Black, White, Gold; Accessories: ...). Edy picked titles
  inside the one Options column, bold black like the BK codes. Stored as one value, `"Reflector\nBlack\nWhite"`, which the
  PDF already printed that way, so no `CAT_LAYOUT_VERSION` bump. An option without values is only its name, as before.
- Form: `catOrdOptionsCellHtml` is a box with the name and its values as chips. Enter adds one, "Black, White, Gold" adds
  three, Enter on the empty box goes on. The pin keeps the whole group; a new box offers pinned and family groups under Saved.
- Product Builder: `gpbSplitGroups` gives each group its own pick, left out until chosen, written as "Reflector: Gold". A short
  code with its text ("EM", "Emergency") is one option, not a group.

## Typing on a focused drop-down writes into it (2026-12-25)

- Edy: Enter moves to the next box, but on a drop-down nothing could be typed. Now the first key (or a paste) turns any
  drop-down that has "Custom…" into its text box (`selType`, next to the Enter/Tab code), with the matching choices under it
  (`attachAutocomplete`, arrow down + Enter picks one). Text equal to a choice becomes that choice ("mtr" → "MTR").
- Space, arrows and a click still use the list. While a list is open by mouse, the browser keeps the keys (type-to-find).
- New drop-downs get this for free if they have a `__custom__` option whose change handler puts a text box in the same place.

## Datasheet: custom measurement in the ( ) of Size and Cut Out (2026-12-25)

- Edy sometimes needs only some dimensions (Ø, or Ø*L, or L*W). In the crafting table form Size and Cut Out have a
  **Custom** tick. Ticked: buttons Ø / L / W / H, joined with * and always in that standard order, whichever is picked
  first (again = taken out), and a box where anything can be typed (letters are put in order on leaving it). It prints as "Size (Ø*L)" and is never changed by the automatic header.
- Not ticked, or ticked with nothing picked = as before (Size follows the values, Cut Out has no brackets).
- Saved as `dim` on the ordering column, not in the label, so every check on "Size" / "Cut Out" keeps working. Copy it
  along wherever a column is copied. `catOrdHeaderOf` (JS) and `html_engine.column_header` build the header. Datasheets
  without it print the same, so no `CAT_LAYOUT_VERSION` bump. Enter/Tab skip these boxes.

## Datasheet: Technical Specifications on one line, drag order, IK Rating (2026-12-25, layout v30)

- Several values of one specification print one after the other ("IP65, IP67") and wrap only at the end of the underline
  (`html_engine._one_line_spec`). The saved data keeps one value per line.
- A line broken with Shift+Enter, and extra spaces, inside one value print exactly as typed (Edy, 2026-12-25). In the saved data
  that break is U+2028, since a newline separates two values: go through `catSpecPack` / `catSpecUnpack` (JS).
- Each row has a ⠿ grip (`specRowDragStart`/`specRowDrop`); the PDF follows the order of `specs`. A new datasheet always
  starts in the standard order. Change the row order only through `changeCatSpecRows`, which moves the "typing mode" marks along.
- Outdoor (Product Type, or a category in the Outdoor group) gets an IK Rating row under IP Rating, wherever that is
  (`syncCatIkSpec`). It runs when one of the two is picked, not when a saved datasheet is opened. Leaving Outdoor takes the row
  out only while it is empty. IP and IK share `CAT_SPEC_PREFIX`.

## Datasheet: W/m for strip lights and neon flex (2026-12-25, layout v31)

- They are sold by the metre: Power prints as W/m and Lumen as lm/m (W/m × lm/W). Everything else keeps W.
- Picking a category with strip/neon in its name switches the whole datasheet
  (`syncCatPowerUnit`, `catIsPerMetre`); leaving it switches back. The **W | W/m** buttons on the Power row, or typing "14.4W/m",
  change it by hand. One unit per datasheet, `CAT_POWER_UNIT`, saved as `power_unit`. The dropdown then offers `CAT_PER_METRE_PRESETS`.
- Values are stored with their unit, so PDF, Ordering Table and Product Builder just follow. The Ordering Code keeps "14.4W" (no "/").
- Datasheets saved before this have no `power_unit`: `html_engine.per_metre_power` (inside `clean_datasheet`) converts them once by
  category. The numbers are not changed, so a sheet that held the watts of a whole roll must be corrected by hand.

## Datasheet: special colors in the CCT column (2026-12-25, layout v32)

- Edy: Red, Green, Blue, tunable color and similar go under the temperatures, after a separator, and never get a K. The user
  decides which colors exist: typing one in "Custom / add a color…" adds it to the list (`cat_cct_special`, also in Manage Lists).
- A CCT value with a word in it is a special color (`cctIsSpecial` in JS, `cct_is_special` in html_engine). Stored like the
  temperatures, code then name ("R\nRed", "TW\nTunable White"); an all-capitals one is only its name ("RGB").
- Form and PDF both put temperatures first, then a line (Edy: short, not touching the edges of the box, ends pointed and fading, same color as the other table lines), then the colors, whatever order they were picked in.
- "RedK", saved while every typed value got a K, is cleaned by `cctTidy` / `tidy_cct`, for known color words only (never "Pink").

## Datasheet: separate wattages kept when a datasheet is opened again (2026-12-25)

- Edy (SLCEL): 15+ wattages became one "4.5-19.2W/m" in row 1 of the crafting table. The Power specification is saved as its
  printed text; opened again it was one value, and the next change on that row copied it over the whole Power column.
- `catSpecPowerUnpack` (run by `populateCatForm`, so also on tab switches and drafts) takes the separate wattages back from the
  table. If the text and the table differ, `CAT_POWER_APART` stops the copy from the specification to the table.

## Datasheet: Strip Lights layout (2026-12-26)

- Edy: one datasheet per type of strip, with the differences in the crafting table; picking Series/Category Strip Lights must
  switch the form to this layout. `syncCatStrip` runs only when the user changes Series/Category, never on opening a saved one.
- `CAT_STRIP` (saved as `strip_table`: `white` | `color` | `tunable` | empty) picks the columns (`catStripCols`); the "Strip table" buttons
  change it or go back to the standard table. Columns and rows with something typed in are never thrown away.
- These columns have one value per row on purpose ("Voltage", "IP Rating", not the shared "Input Voltage" / "Options"). The lumen
  columns hold the supplier's printed values: nothing recalculates them.
- Size is width x height (`W*H`) without a D1/D2 code. Extra specification rows: `CAT_STRIP_SPECS`. The two bottom photo zones are joined
  for the strip drawing.
- Tunable strips (Edy, 2026-12-26): no CCT Range column and no Warm / Cool words. Each color temperature is a column by its number
  ("2700K (lm/m)", "6500K (lm/m)"), "Mixed" is the light with both on. What kind it is (Dim to warm, Pixel, Neon...) is the grey text
  under the Model No. (`catModelShape`).
- PDF: with `strip_table` set, the table starts under the photos and runs over the next pages with its header on each
  (`stripTableFlow` in sololuce_datasheet.html, which also shares out the column widths for the lowest rows). Other datasheets are not
  touched, so CAT_LAYOUT_VERSION stayed the same.

## Drafts: one file per draft, photos apart, older copies (2026-12-26)

- Edy has 80 datasheet drafts waiting for pictures. They were all in one `drafts/<BRAND>.json`, photos inside, rewritten every 5 s
  (would be ~500 MB per save). Now `drafts_store.py`: `drafts/<BRAND>/<id>.json` (text), `drafts/photos/<sha1>.txt` (each photo once,
  checked against its fingerprint when read), `drafts/<BRAND>/history/<id>/` (last 10 copies, one per 10 min, always when a save has
  fewer photos or another name). A draft that can't be read is replaced by its newest good copy; the others are not touched.
- The old single file is read, never changed: an older version of the app on the same PC still works, and what it saves is taken over
  (`_import_legacy`; `state.json` remembers deleted ids). Replaces everything said earlier here about `load_drafts`/`save_drafts`.
- In Python, drafts carry `draftphoto:<sha1>` references. Anything that needs the pictures calls `drafts_store.with_photos()`.
- `GET /api/drafts` returns rows only (name, category, which of the 3 pictures are there), never the form. `GET /api/draft?id=` returns
  one draft with photos; `loadDraft` in the page is async because of that. `/api/draft-thumb`, `/api/draft-history`, `/api/draft-restore`.
- Cloud copy: `system/drafts_backup/<PC>/...`, only what changed, every 45 s (`_sync_drafts_to_cloud`). The daily backup zip skips the photos.
- All Docs > Drafts has the side menu Edy picked (picture filter + category together, `renderDraftRows`). The Drafts button and the box at
  start are grouped by category too (`draftGroupsHtml`). "Pictures ready" = product, application and drawing (`_DRAFT_PICS`).

## Manage Lists: every datasheet box (2026-12-26)

- Edy could not delete a Mounting Type or Diffuser value: those lists were never in Settings. Settings > Lists now has one list per
  Technical Specification (`/api/settings-spec-lists`, addressed as `cat_spec_values:<label key>` through `_managed_list`), plus
  Power (W/m) and Shape. A new box that remembers values must get a list there too.
- What a dropdown offers from the family's other datasheets or a pin is first saved in this PC's lists (`catHistSyncLists`), so it can be deleted.
- Deleting also takes the pin away and is remembered in `cat_removed_values` {kind: [values]}: family datasheets, defaults in `load_cfg`,
  or passing through a box that still holds the value (`catDeletedUntouched`) don't bring it back. Typing or pinning it again does.
- Datasheets already made keep the value. The limit of 5 own wattages is gone. No PDF change.

## Document tabs with many open: like Chrome (2026-12-26)

- Up to 40 tabs per document type (`MAX_DOC_TABS`, was 10). They shrink together and always fit, never scroll (Edy). The open tab
  keeps at least 84px and its ×; a tab under 70px loses its × so a click opens it (`@container` rule on `.doctab`).
- `holdTabWidths`: while tabs are closed with the mouse the widths stay, so the next × is under the pointer; released when it leaves.
- `#tabcard` on hover: full name, type and number. The wheel button closes a tab. Listeners sit on the strip (`initDocTabStrip`),
  since `renderDocTabs` rebuilds the tabs.

## Spelling: the red line stayed on screen while scrolling (2026-12-26)

- Edy: the mark of a mistake floated over the form after its word was scrolled away. `.sp-mirror` is placed in the nearest positioned
  block, and the form's scrolling area (`.left`) was not one. `spAnchor` makes the scrolling area positioned when a mark is first drawn, so
  a new scrolling area needs nothing extra. A mark whose box gets hidden is hidden too.

## Datasheet: Product Type is two buttons, Indoor and Outdoor (2026-12-26)

- Edy: no strip/neon choice there. Click a lit button again for neither. `cat-producttype` is a hidden input now: set it with
  `setCatProductType(v)`, never `.value=`.
- Strip lights and neon flex are known by Series/Category only (W/m, Strip Lights layout, Class 3 badge, their own section in the
  printed catalogue, `catalog_builder.group_and_order`). Indoor / Outdoor adds its "inside / outside buildings" badge to them.
- Class 3 is not added to a strip or neon on mains voltage (`catIsMains`), but one already on the datasheet stays.
- Older data with `product_type: "Striplight"` opens with neither button lit and keeps its W/m and Class 3.

## Quotation: locations (2026-12-26)

- Edy: where the client wants each light. A **Locations** tick in the Line items header (QTN2 only, `#loc-on`, saved as `show_locations`)
  gives every item one or more location names, `items[].locations = [names]`. Unticking only hides them. Edy picked a Location column
  before Photo with names only (no quantity per location).
- With it on, the same light (description, type, unit, price) prints as one line: total quantity, every location
  (`html_engine.group_same_items`). The form and the saved data keep the lines as typed, so a DO or invoice made from it does too.
- The drop-down offers this quotation's locations, then the project's, then other projects'. It is read from the saved quotations
  (`locations` in `/api/index`), no list of its own. Quotations without the tick print as before.

## Datasheet: Series/Category follows Product Type, and back (2026-12-26)

- Edy: with Indoor lit the category list offers only indoor categories, with Outdoor only outdoor ones (`catSeriesFits`). Picking a
  category sets Product Type to its group (`catTypeFromSeries`). Neither lit = all categories.
- Categories without an Indoor / Outdoor tag are always offered. A new one typed in gets the tag of the lit button.
- Changing Product Type by hand never clears the chosen category (Strip Lights or Downlights can be sold for outdoor). Opening a saved
  datasheet changes neither.

## All Docs: total datasheets (2026-12-29)

- Edy: an orange label at the top right of the Sololuce Datasheet tab (`#cat-total`, pick B of 3) shows how many datasheets there are.
- `cat_total` in `/api/index` is counted before the "own documents only" filter, so everyone sees the total of all users. One per
  datasheet (revisions count once), drafts not counted. Search and filters don't change it.

## All Docs > Sololuce Datasheet: menu, pictures, side panel (2026-12-29)

- Edy picked C of 3: categories on the left (Indoor / Outdoor are clickable too), products with picture, colors, power and IP in the
  middle, the clicked product on the right with its details and all the buttons. Only the product picture, no application or drawing.
- `renderDatasheetRows` draws this tab only; the All tab keeps the normal rows. The facts come from `sheet` in `/api/index`
  (`_sheet_facts`), pictures from `/api/sheet-photo` (cached per save, small and big made together).
- A category's group is its section in the category list, else the datasheet's Product Type, else "Other".
- The page preview shows when pointing at a picture, not at the whole row. Row numbers count the whole list, also with a category picked.
- `--adtop` (`allDocsStickyTop`) keeps this menu, the panel and the Drafts menu under the top bar while scrolling.

## Edit mode: Cancel edit (2026-12-29)

- Edy: a button next to Generate to leave an edit without changing anything (pick B of 3). `#rib-cancel` in the ribbon, shown only in
  Edit mode, for every document type. It replaced the small "Close ✕" at the top right.
- `cancelEdit()` leaves at once when nothing was changed, otherwise asks. `leaveEdit()` also deletes the draft autosave made during that
  edit, but not one the user made with Save as Draft (`EDIT_KEEP_DRAFT`).
