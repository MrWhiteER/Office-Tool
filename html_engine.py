"""
HTML/PDF document engine
------------------------
Renders the new pixel-fidelity document designs (ported from the
"Company Templates Rebuild" design handoff) via a real headless-Chromium
render (Playwright), instead of the openpyxl/LibreOffice xlsx pipeline used
by QTN/INV/DO. See engine.HTML_DOC_TYPES for which doc types use this path.

Fonts (Archivo, IBM Plex Sans) are loaded from Google Fonts at render time —
this machine has normal internet access, matching how the original design
pack previews. If offline reliability ever matters, self-host the two font
files and swap the <link> tags in templates_html/*.html for a local
@font-face instead.
"""
import os, re, math, base64, datetime, json, threading, atexit
import html as _html
from decimal import Decimal, ROUND_HALF_UP

# Must happen before `import playwright...` (below) ever runs, and before
# any PyInstaller-frozen build's own bundled playwright driver gets a
# chance to resolve its default browser path. A frozen build's bundled
# driver package looks for browsers in ITS OWN ".local-browsers"
# subfolder next to itself — empty, since freezing never re-downloads
# Chromium — instead of the real per-user cache
# (%LOCALAPPDATA%\ms-playwright) `playwright install` actually populated
# on this machine (confirmed directly: an unset PLAYWRIGHT_BROWSERS_PATH
# in a frozen .exe raised "Executable doesn't exist at ...\_internal\
# playwright\driver\package\.local-browsers\..."). Pinning this env var
# forces Playwright to always use that one real, shared cache regardless
# of how/where the calling code was packaged — harmless and correct in
# normal `python app.py` use too, where it's simply already the default.
os.environ.setdefault("PLAYWRIGHT_BROWSERS_PATH", os.path.expandvars(r"%LOCALAPPDATA%\ms-playwright"))

from collections import Counter
from jinja2 import Environment, FileSystemLoader
from markupsafe import Markup, escape
import engine
import runtime_manager

# Reuses engine.BASE (not its own recomputation) so both modules agree on
# one resource root — see engine.py's own comment on why this can't just
# be os.path.dirname(__file__) once the app is a frozen .exe.
BASE = engine.BASE
TEMPLATES_HTML = os.path.join(BASE, "templates_html")
DOC_HTML_STATIC = os.path.join(BASE, "static", "doc_html")
FONTS_DIR = os.path.join(BASE, "static", "fonts")

_jinja_env = Environment(loader=FileSystemLoader(TEMPLATES_HTML))

_font_cache = {}
def _font_data_uri(filename):
    """Self-hosted webfont (see static/fonts/) inlined as a data URI, same
    pattern as the logo/doc-page.js — cached in memory since these never
    change during the process's lifetime. Was previously a Google Fonts
    <link> fetched at render time; that per-render network round-trip (even
    when cached by Chromium) was the single biggest cost in a render, often
    ~500ms — inlining removes it entirely, on top of not depending on the
    machine having internet access."""
    if filename not in _font_cache:
        with open(os.path.join(FONTS_DIR, filename), "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        mime = {".otf": "font/otf", ".ttf": "font/ttf"}.get(os.path.splitext(filename)[1].lower(), "font/woff2")
        _font_cache[filename] = f"data:{mime};base64,{b64}"
    return _font_cache[filename]


def _venera_src():
    """Venera, the datasheet header font (Edy, 2026-12-14). Whichever of
    static/fonts/venera.woff2/.otf/.ttf is bundled; "" if none, and the
    template then falls back to Neuropol."""
    for ext in (".woff2", ".otf", ".ttf"):
        if os.path.exists(os.path.join(FONTS_DIR, "venera" + ext)):
            return _font_data_uri("venera" + ext)
    return ""

# Company masthead info — constant across every document for a brand.
# Only Artemis is filled in for now (this design pack is Artemis-specific);
# other brands fall back to Artemis's info until their own is supplied.
COMPANY_INFO = {
    "ADS": {
        "name": "ADS Lighting L.L.C",
        "poBox": "", "city": "", "mobile": "", "tel": "", "trn": "",
        "website": "adslightings.com",
    },
    "ARTEMIS": {
        "name": "Artemis Electricals Est",
        "poBox": "21547",
        "city": "Dubai, UAE",
        "mobile": "+971 50 6431352",
        "tel": "+9714 452 8239",
        "trn": "100294715600003",
    },
    # Edy (2026-12-19): Sololuce and Watt print their own name only. Their
    # P.O. Box, phone, TRN and bank aren't known yet, so those lines stay
    # hidden; never fall back to Artemis's details.
    "SOLOLUCE": {
        "name": "Sololuce Lightings",
        "poBox": "", "city": "", "mobile": "", "tel": "", "trn": "",
        "website": "www.sololucelightings.com",
    },
    "WATT": {
        "name": "Watt Electricals L.L.C",
        "poBox": "", "city": "", "mobile": "", "tel": "", "trn": "",
    },
}

# Document colours per brand. Every HTML doc template reads its accent
# colours from `theme` (rule = line under the header, accent = short bar
# under the title, pill = status badge, thead = table header, total = total
# bar, edge = left bar on Notes/Terms, primary = any other coloured text).
# Artemis keeps its original navy/amber look. ADS uses black text, a dark
# grey with the logo red on lines only; ADS_SHADE (1-5) picks the grey.
_ARTEMIS_THEME = {
    "primary": "#33526e", "rule": "#33526e", "accent": "#f5a623", "pill": "#33526e",
    "thead": "#33526e", "thead_line": "#4a6680", "total": "#33526e",
    "total_label": "#c3cfdd", "total_sub": "#dbe3ec", "edge": "#33526e",
    "row_tint": "#f8fafb", "total_amount": "#ffffff",
}
ADS_RED = "#e5484d"     # the logo's red (#ed1c24), a touch softer
# Edy (2026-12-17): text black with soft grey labels, symbols and blocks
# (table header, total bar, status badge) in a dark grey, every separator
# and line (header rule, bar under the title, side bars) in red.
ADS_SHADES = {
    1: "#3d3f43",   # graphite
    2: "#4a5361",   # slate
    3: "#5b6470",   # steel
    4: "#5c5650",   # warm grey
    5: "#475558",   # gunmetal
}
ADS_SHADE = 1

def _mix_white(hex_color, amount):
    h = hex_color.lstrip("#")
    rgb = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(c + (255 - c) * amount):02x}" for c in rgb)

def ads_theme(shade=None):
    shade = ADS_SHADE if shade is None else max(1, min(5, int(shade)))
    g = ADS_SHADES[shade]
    return {
        "primary": g, "pill": g, "thead": g, "total": g,
        "thead_line": _mix_white(g, 0.25),
        "total_label": _mix_white(g, 0.75), "total_sub": _mix_white(g, 0.85),
        "rule": ADS_RED, "accent": ADS_RED, "edge": ADS_RED,
        "row_tint": "#f7f8f9", "total_amount": "#ffffff",
    }

def brand_doc_style(brand, shade=None):
    """Theme + logo for a brand's HTML documents (merged into each context)."""
    brand = (brand or "ARTEMIS").upper()
    if brand == "ADS":
        return {"theme": ads_theme(shade), "logo_src": _brand_logo_data_uri("ADS")}
    # Every profile prints its own logo. Sololuce and Watt used to get no
    # logo_src here, so render_pdf fell back to the Artemis logo.
    return {"theme": dict(_ARTEMIS_THEME), "logo_src": doc_logo_data_uri(brand)}

def company_info(brand):
    brand = (brand or "ARTEMIS").upper()
    if brand in COMPANY_INFO:
        return COMPANY_INFO[brand]
    return {"name": engine.BRANDS.get(brand, brand), "poBox": "", "city": "",
            "mobile": "", "tel": "", "trn": ""}

# Bank details block on the Invoice — ported verbatim from the bundled
# INV.xlsx templates (cells C23/C24), which use this exact same static
# text for every brand (ARTEMIS/SOLOLUCE/ADS/WATT all carry byte-identical
# C23/C24 content — confirmed by reading each template directly), same
# "only Artemis is really configured, everyone else inherits it" state as
# COMPANY_INFO above.
BANK_INFO = {
    "ADS": {
        "heading": "ADS LIGHTING L.L.C BANK INFO:",
        "account_name": "ADS LIGHTING L.L.C",
        "account_no": "3004018910000001",
        "iban": "AE680973004018910000001",
        "currency": "AED",
        "bank_name": "Al Maryah Community Bank LLC",
        "branch": "",
        "swift_code": "E097AEXX",
    },
    "ARTEMIS": {
        "heading": "ARTEMIS ELECTRICAL EST BANK INFO:",
        "account_name": "Artemis Electrical Est",
        "account_no": "3708438234701",
        "iban": "AE740340003708438234701",
        "bank_name": "Emirates Islamic Bank",
        "branch": "El Al TWAR",
        "swift_code": "MEBLAEAD",
    },
}

def bank_info(brand):
    brand = (brand or "ARTEMIS").upper()
    # No bank on file for a brand = no bank block (never another brand's).
    return BANK_INFO.get(brand)

# ----------------------------------------------------------------------------
# Shared money math for the Discount & VAT card (percent / fixed / target-price
# for discount; percent / fixed for VAT) — same rules as the xlsx QTN/INV
# path (engine._write_summary_block), reimplemented here in plain Python
# since there's no spreadsheet formula engine in this pipeline.
# ----------------------------------------------------------------------------
_NUM_JUNK_RE = re.compile(r"[^0-9.\-]")

def _f(v, default=0.0):
    """Number from a form value. Prices/qty are free-text boxes, so people
    type "1,250.00", "AED 400" or "1 250" — float() rejects all of those and
    the line used to count as 0 (Amount in Words then said "Zero AED Only").
    Commas, spaces and currency text are dropped before converting."""
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        f = float(v)
        return f if math.isfinite(f) else default
    if v is None:
        return default
    s = str(v).strip()
    try:
        f = float(s)
    except ValueError:
        s = _NUM_JUNK_RE.sub("", s)
        # Keep a leading minus only; a stray "-" elsewhere (e.g. "AED-400")
        # isn't a sign.
        neg = s.startswith("-")
        s = s.replace("-", "")
        if s.count(".") > 1 or s in ("", "."):
            return default
        try:
            f = float(s)
        except ValueError:
            return default
        if neg:
            f = -f
    return f if math.isfinite(f) else default


# Line-item descriptions follow Edy's format (2026-12-04): the SIZE/CUTOUT,
# BRAND and CODE lines print bold. Plain-text descriptions (Invoice, Delivery
# Order, Proforma, Credit Note come from a textarea) get escaped and those
# lines wrapped in <b>; a description that's already HTML (Quotation/PO
# richbox) is left alone, its bold is already in the markup.
_BOLD_DESC_LINE = re.compile(r"^\s*(SIZE|CUTOUT|BRAND|CODE)\s*:", re.I)

def _plain_desc_html(text):
    text = text or ""
    if re.search(r"<(b|br|i|u|div|span|font|strike|p)\b[^>]*>|</", text, re.I):
        return text
    return "\n".join("<b>%s</b>" % _html.escape(l) if _BOLD_DESC_LINE.match(l) else _html.escape(l)
                     for l in text.split("\n"))

def compute_totals(items, discount=None, vat=None):
    discount = discount or {}
    vat = vat or {}
    subtotal = sum(_f(it.get("qty")) * _f(it.get("price")) for it in items)

    discount_enabled = bool(discount.get("enabled"))
    discount_amount = 0.0
    if discount_enabled:
        mode = discount.get("mode", "percent")
        value = _f(discount.get("value"))
        if mode == "percent":
            discount_amount = subtotal * value / 100
        elif mode == "fixed":
            discount_amount = value
        elif mode == "target":
            discount_amount = max(subtotal - value, 0.0)
    price_after_discount = subtotal - discount_amount
    base_for_vat = price_after_discount if discount_enabled else subtotal

    vat_enabled = bool(vat.get("enabled"))
    vat_amount = 0.0
    vat_pct = None
    if vat_enabled:
        vmode = vat.get("mode", "percent")
        vvalue = _f(vat.get("value"))
        if vmode == "percent":
            vat_amount = base_for_vat * vvalue / 100
            vat_pct = vvalue
        else:
            vat_amount = vvalue

    total = base_for_vat + vat_amount
    return {
        "subtotal": subtotal,
        "discount_enabled": discount_enabled,
        "discount_amount": discount_amount,
        "price_after_discount": price_after_discount,
        "vat_enabled": vat_enabled,
        "vat_amount": vat_amount,
        "vat_pct": vat_pct,
        "total": total,
    }

def money(v):
    d = Decimal(str(_f(v))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{d:,.2f}"

def _fmt_date(date_iso):
    """DD.MM.YYYY, matching the xlsx pipeline's engine._fmt_date — falls
    back to the raw string if it isn't a valid ISO date (e.g. blank draft)."""
    try:
        return engine._fmt_date(date_iso)
    except (ValueError, TypeError):
        return date_iso or ""

def num_display(v):
    """Whole numbers show as '20', not '20.0' (qty/etc — money() always
    wants 2dp so it's kept separate)."""
    f = _f(v)
    return str(int(f)) if f == int(f) else str(f)

# ----------------------------------------------------------------------------
# Amount in words (AED) — no existing converter in the codebase (the xlsx
# template leaves "Amount in words" blank for manual entry), so this is a
# small self-contained one, not a port of anything.
# ----------------------------------------------------------------------------
_ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
         "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
         "Seventeen", "Eighteen", "Nineteen"]
_TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]

def _three_digit_words(n):
    words = []
    if n >= 100:
        words.append(_ONES[n // 100] + " Hundred")
        n %= 100
    if n >= 20:
        tens_word = _TENS[n // 10]
        if n % 10:
            tens_word += "-" + _ONES[n % 10].lower()
        words.append(tens_word)
    elif n > 0:
        words.append(_ONES[n])
    return " ".join(words)

def _int_to_words(n):
    if n == 0:
        return "Zero"
    scales = [(10**12, "Trillion"), (10**9, "Billion"), (10**6, "Million"), (1_000, "Thousand")]
    parts = []
    for scale, name in scales:
        if n >= scale:
            count = n // scale
            n %= scale
            # count can exceed 999 only past the biggest scale; recurse so it
            # still reads properly instead of "Ten Hundred Trillion".
            chunk = _int_to_words(count) if count > 999 else _three_digit_words(count)
            parts.append(f"{chunk} {name}")
    if n:
        parts.append(_three_digit_words(n))
    return " ".join(parts)

# Document currencies (Edy 2026-12-04: "currency change availability").
# Picked per document in Build (Discount & VAT card) and saved as
# data["currency"]; anything missing/unknown prints as AED like before.
# Only 2-decimal currencies, since money() always prints 2dp.
CURRENCY_SUBUNITS = {
    "AED": "Fils", "USD": "Cents", "EUR": "Cents", "GBP": "Pence",
    "SAR": "Halalas", "QAR": "Dirhams", "INR": "Paise", "CNY": "Fen",
}

def doc_currency(data):
    code = str((data or {}).get("currency") or "AED").strip().upper()
    return code or "AED"

def number_to_words(amount, currency="AED", subunit=None):
    if subunit is None:
        subunit = CURRENCY_SUBUNITS.get(currency, "Cents")
    # Same 2-decimal rounding money() prints, so the words always match the
    # Total figure (round() and float math disagreed on some .xx5 values).
    amt = Decimal(str(_f(amount))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    neg = amt < 0
    amt = abs(amt)
    whole = int(amt)
    fils = int((amt - whole) * 100)
    words = _int_to_words(whole) + f" {currency}"
    if fils:
        words += f" and {_int_to_words(fils)} {subunit}"
    return ("Minus " if neg else "") + words + " Only"

def _logo_data_uri():
    path = os.path.join(DOC_HTML_STATIC, "artemis-logo.png")
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:image/png;base64,{b64}"

# Brand logo for the Sololuce datasheet header — reuses the same PNG the brand
# switcher already uses (static/logos/<brand>.png), unlike the QTN2 pipeline's
# own baked-in Artemis-only logo above.
STATIC_LOGOS = os.path.join(BASE, "static", "logos")
BRAND_WEBSITE = {"SOLOLUCE": "www.sololucelightings.com", "ADS": "adslightings.com"}

def _brand_logo_data_uri(brand):
    path = os.path.join(STATIC_LOGOS, f"{(brand or 'sololuce').lower()}.png")
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:image/png;base64,{b64}"

def doc_logo_path(brand):
    """The logo file a brand's documents print. Artemis keeps the document
    logo it always had (static/doc_html/artemis-logo.png); every other brand
    uses its own static/logos/<brand>.png. Never another brand's logo: an
    unknown brand gets no fallback to Artemis."""
    brand = (brand or "ARTEMIS").upper()
    if brand == "ARTEMIS":
        return os.path.join(DOC_HTML_STATIC, "artemis-logo.png")
    return os.path.join(STATIC_LOGOS, f"{brand.lower()}.png")

def doc_logo_data_uri(brand):
    brand = (brand or "ARTEMIS").upper()
    return _logo_data_uri() if brand == "ARTEMIS" else _brand_logo_data_uri(brand)

# ----------------------------------------------------------------------------
# Sololuce Product Datasheet (CAT) — spec-badge icon library.
# Every badge is a real image, not a hand-drawn approximation: the user
# supplied the actual PNG set Sololuce uses (39 of them, one per icon), copied
# read-only from F:\...\4. SOLOLUCE\1. CATALOGUE\Edgar\4. Back Pages\ICONS
# into static/cat_badges/ (see app.py's cat_badge_library config default for
# the key/label/filename seed list). Each PNG is fully self-contained — icon,
# caption text, and border are already baked in by the original designer
# (e.g. "IP54" or "DALI" is printed inside the image itself) — so there is no
# per-product value to overlay at render time; picking a badge just means
# picking the one specific pre-made image that already says the right thing
# (e.g. a product rated IP65 uses a different library entry than one rated
# IP44, rather than one generic "IP" badge with a number typed in after).
# The library lives in config.json, not hardcoded here, specifically so the
# user's own "+ Add Custom Badge" uploads (any new icon they add, with
# whatever name/details they like) show up next to the original 39 with zero
# code changes — see app.py's /api/cat-badges-add.
# ----------------------------------------------------------------------------
CAT_BADGES_DIR = os.path.join(BASE, "static", "cat_badges")
# Custom "+ Add Custom Badge" uploads (app.py's /api/cat-badges-add) are
# written to engine.DATA_BASE, not BASE — same read-only-bundled-resources-
# vs-writable-persistent-data split as everything else the app writes at
# runtime (see engine.py's own BASE/DATA_BASE docstring). In a normal `python
# app.py` dev run the two are literally the same folder, so this distinction
# was invisible there; in the real packaged app BASE is the PyInstaller
# _internal folder (replaced wholesale on every update) while DATA_BASE is
# the folder next to OfficeTool.exe (untouched by an update) — writing a
# custom badge into BASE would just get silently deleted the next time the
# app updates.
CAT_BADGES_DIR_DATA = os.path.join(engine.DATA_BASE, "static", "cat_badges")

def _load_badge_library():
    # Real, confirmed bug this fixes — "the Badges in the software are not
    # showing up" (only in the actual installed app, never in a dev
    # `python app.py` run, which is exactly what pointed at this): this used
    # to read BASE/config.json, but the live, ever-updated config.json
    # app.py's own load_cfg()/save_cfg() actually read and write lives at
    # engine.DATA_BASE/config.json (see app.py's CONFIG constant) — a
    # DIFFERENT file in the packaged app, where BASE (_internal) and
    # DATA_BASE (next to the exe) are genuinely different folders. Whatever
    # happened to be bundled at BASE/config.json (if anything at all — it's
    # user data, not a resource PyInstaller has any reason to bundle) was a
    # frozen build-time snapshot nothing ever kept in sync, so cat_badge_library
    # read from it was empty or stale — silently dropping EVERY badge, not
    # just custom ones (badges_for() below skips any key that doesn't
    # resolve against this library, rather than erroring).
    try:
        with open(os.path.join(engine.DATA_BASE, "config.json"), encoding="utf-8") as f:
            cfg = json.load(f)
        return cfg.get("cat_badge_library", [])
    except (OSError, ValueError):
        return []

def _badge_image_data_uri(filename):
    # Custom uploads live under DATA_BASE (see CAT_BADGES_DIR_DATA's own
    # comment); the original 39 ship bundled under BASE. Try the writable
    # location first — a custom badge's filename/key never collides with one
    # of the original 39 (api_cat_badges_add() uniquifies against the whole
    # library), so there's no ambiguity in checking both.
    for directory in (CAT_BADGES_DIR_DATA, CAT_BADGES_DIR):
        path = os.path.join(directory, filename)
        if os.path.isfile(path):
            break
    else:
        path = os.path.join(CAT_BADGES_DIR, filename)  # let the original open() raise its own real error
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    ext = os.path.splitext(filename)[1].lstrip(".").lower() or "png"
    return f"data:image/{ext};base64,{b64}"

BADGES_PER_ROW = 10  # Edy: never more than 10 badges in one line

def _badge_aspect(src):
    """Width / height of a badge image (the DIP Switch one is a wide
    rectangle, not a square). 1 when the image can't be read."""
    try:
        import io
        from PIL import Image
        with Image.open(io.BytesIO(base64.b64decode(src.split(",", 1)[1]))) as im:
            return round(im.width / im.height, 4)
    except Exception:
        return 1.0

def badge_layout(badges, gap=8, max_height=34):
    """Rows of at most BADGES_PER_ROW badges plus the one height they all
    share: the usual 34px, or less when the widest row needs it to fit."""
    rows = [badges[i:i + BADGES_PER_ROW] for i in range(0, len(badges), BADGES_PER_ROW)]
    fits = [f"calc((100cqw - {(len(r) - 1) * gap + 0.5}px) / {sum(b['aspect'] for b in r):.4f})" for r in rows]
    return {"rows": rows, "gap": gap, "height": f"min({max_height}px, {', '.join(fits)})" if rows else ""}

def badges_for(selected):
    """selected: [{key}] as posted from the Build form -> [{key, label, src}]
    for the template, resolving each key against the persisted badge library
    (config.json) so a user-added custom badge works identically to one of
    the original 39. Silently skips a key that no longer resolves (library
    entry deleted / image file missing) rather than breaking the render."""
    library = {b["key"]: b for b in _load_badge_library() if b.get("key")}
    out = []
    for item in (selected or []):
        key = (item.get("key") or "").strip()
        b = library.get(key)
        if not b:
            continue
        try:
            src = _badge_image_data_uri(b["filename"])
        except OSError:
            continue
        out.append({"key": key, "label": b.get("label", key), "src": src,
                    "aspect": _badge_aspect(src)})
    return out

def _doc_page_js_data_uri():
    path = os.path.join(DOC_HTML_STATIC, "doc-page.js")
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:text/javascript;base64,{b64}"

_tls = threading.local()

def _get_browser():
    """One persistent headless Chromium, launched lazily and kept alive for
    the process's lifetime, instead of a fresh launch (~1s) per render.
    Playwright's sync API is pinned to whichever thread starts it, so this
    is cached thread-local — safe and effective ONLY because every caller
    now goes through the dedicated worker thread below (_worker_loop),
    which is the single, real, long-lived thread that ever calls this.
    That distinction mattered in practice: confirmed directly (live
    timing + a thread-name/id print) that Flask's dev/request threads are
    NOT stable across requests — each /api/preview-draft call landed on a
    genuinely different Thread-N, so a naive threading.local() cache here
    was silently useless (a "cache" that's never hit twice is just
    overhead with extra steps) and every render was paying full
    browser.new_page() cost (~600-750ms) regardless. Funneling all
    rendering through one dedicated thread is what makes this cache
    (and _get_page()'s) actually pay off."""
    browser = getattr(_tls, "browser", None)
    if browser is not None:
        try:
            if browser.is_connected():
                return browser
        except Exception:
            pass
    from playwright.sync_api import sync_playwright
    _tls.playwright = sync_playwright().start()
    # The packaged app used to depend on a SEPARATELY-installed Chromium
    # (`playwright install chromium`, living outside the app entirely in
    # %LOCALAPPDATA%\ms-playwright) — confirmed directly, across many
    # live reproduction attempts against the real installed app (including
    # a real user's own normal launch, not just automated testing), to be
    # fundamentally unreliable: Playwright's own default resolution picks
    # the wrong browser variant (chrome-headless-shell, which has no
    # PDF/print support at all) in a frozen build, AND — more
    # fundamentally — that external folder can become entirely invisible
    # to this app in some launch contexts even though it demonstrably
    # exists (confirmed independently from outside the process, and
    # confirmed by BOTH Python's own checks AND Playwright's separate
    # Node-side check agreeing it "doesn't exist"). Whatever the real
    # cause, depending on anything outside the app's own installed files
    # is the actual problem.
    #
    # Fix: bundle the real chrome.exe INTO the app itself, read through a
    # known local path the same proven-reliable way templates_html/static
    # already are, rather than depending on anything outside the app's
    # own installed files. Falls back to Playwright's own default
    # resolution only for a dev checkout that's never populated a local
    # runtime at all.
    #
    # Checked in order:
    # 1. runtime_manager.BUNDLED_BROWSER_DIR — engine.DATA_BASE/runtime/
    #    bundled_browser, OUTSIDE {app}\_internal\, so ordinary app
    #    updates never touch it (see runtime_manager.py's own module
    #    docstring for the full "why split this out" reasoning: the
    #    ~400MB Chromium payload almost never changes between app
    #    releases, so shipping it in the SAME installer as the app's own
    #    code — which changes almost every release — meant re-downloading
    #    and re-installing the whole browser on every single app update
    #    for nothing). app.py's startup calls
    #    runtime_manager.ensure_runtime() before this is ever reached, so
    #    in the normal case this is already populated by the time any
    #    render happens.
    # 2. BASE/bundled_browser — the OLD bundled-at-PyInstaller-build-time
    #    location. Kept as a fallback (not removed) for a dev checkout
    #    that populated it the old way and hasn't set up RUNTIME_VERSION/
    #    the separate runtime download yet.
    candidate = None
    for bundled_root in (
        runtime_manager.BUNDLED_BROWSER_DIR,
        os.path.join(BASE, "bundled_browser"),
    ):
        if not os.path.isdir(bundled_root):
            continue
        for name in os.listdir(bundled_root):
            p = os.path.join(bundled_root, name, "chrome-win64", "chrome.exe")
            if os.path.isfile(p):
                candidate = p
                break
        if candidate:
            break
    if candidate:
        _tls.browser = _tls.playwright.chromium.launch(executable_path=candidate)
    else:
        try:
            _tls.browser = _tls.playwright.chromium.launch()
        except Exception as e:
            msg = str(e)
            if "Executable doesn't exist" not in msg:
                raise
            browsers_dir = os.environ.get("PLAYWRIGHT_BROWSERS_PATH") or os.path.expandvars(r"%LOCALAPPDATA%\ms-playwright")
            m = re.search(r"chromium_headless_shell-(\d+)", msg)
            if not m:
                raise
            fallback = os.path.join(browsers_dir, "chromium-" + m.group(1), "chrome-win64", "chrome.exe")
            _tls.browser = _tls.playwright.chromium.launch(executable_path=fallback)
    atexit.register(_close_thread_browser, _tls)
    return _tls.browser

def _get_page():
    """One persistent tab, reused across every render on this thread,
    instead of browser.new_page() + page.close() around each one —
    measured directly (live timing added while chasing a real "the
    preview feels slow" report): new_page() alone was costing
    ~600-750ms PER RENDER, not the "~10s of ms" this module used to
    (wrongly, never actually measured) claim — by far the single
    biggest cost in the whole pipeline, ahead of the actual PDF export
    itself (~270ms). set_content() fully replaces a page's DOM/state on
    every call, so reusing one tab is safe — there's nothing left over
    from the previous render for a fresh set_content() not to already
    overwrite."""
    browser = _get_browser()
    page = getattr(_tls, "page", None)
    if page is not None:
        try:
            if not page.is_closed():
                return page
        except Exception:
            pass
    _tls.page = browser.new_page()
    return _tls.page

def _close_thread_browser(tls):
    try:
        tls.browser.close()
    except Exception:
        pass
    try:
        tls.playwright.stop()
    except Exception:
        pass

import queue as _queue

# Every actual Playwright call (browser/page creation, set_content, pdf())
# happens on exactly ONE dedicated background thread, started lazily on
# first use and kept alive for the process's lifetime — never on whichever
# Flask request thread happened to receive the HTTP call. This is what
# makes _get_browser()/_get_page()'s thread-local caching above actually
# work: confirmed directly (a thread-name print, live) that Flask's own
# request threads are a fresh Thread-N every single call, so caching
# Playwright objects against THAT thread was never going to hit twice —
# every render was silently paying full browser.new_page() cost
# regardless of the cache. Request threads never touch Playwright
# directly; they submit a job here and block on its own result queue.
_render_job_queue = _queue.Queue()
_render_worker_lock = threading.Lock()
_render_worker_started = False

class RenderSuperseded(Exception):
    """A queued live-preview render was skipped because the user has
    already moved on (typed more, switched tool or tab) — see
    set_render_skip_check()."""

# Per request thread: an optional callable that returns True once this
# render is no longer wanted. Live previews set it so a render that's
# still waiting in the (single, serial) worker queue is dropped instead
# of making the preview the user is actually looking at wait behind it.
_req_tls = threading.local()

def set_render_skip_check(fn):
    _req_tls.skip = fn

def _render_worker_loop():
    while True:
        html, out_path, result_q, skip = _render_job_queue.get()
        try:
            if skip is not None and skip():
                raise RenderSuperseded()
            _render_html_to_pdf(html, out_path)
            result_q.put((True, out_path))
        except Exception as e:
            result_q.put((False, e))

def _ensure_render_worker():
    global _render_worker_started
    if _render_worker_started:
        return
    with _render_worker_lock:
        if not _render_worker_started:
            threading.Thread(target=_render_worker_loop, daemon=True, name="html-render-worker").start()
            _render_worker_started = True

def render_pdf(template_name, context, out_path):
    """Render a templates_html/<template_name> Jinja2 template with context,
    then print it to PDF via headless Chromium. Logo, doc-page.js, and every
    webfont used by any HTML doc template are all inlined as data URIs, so
    the render has zero filesystem/network dependency — set on every call
    regardless of which fonts the specific template actually references
    (an unused @font-face costs nothing; browsers only fetch a font when
    something on the page actually uses it, and here there's no fetch at
    all since it's already inlined).

    The Jinja2 render itself happens right here, on the CALLING (Flask
    request) thread — cheap, thread-safe, no reason to hop threads for it.
    Only the actual browser work is handed off to the dedicated worker
    thread (see _ensure_render_worker()/_render_worker_loop() above);
    this call blocks until that finishes, so callers see it as a normal
    synchronous function either way."""
    context = dict(context)
    context.setdefault("theme", dict(_ARTEMIS_THEME))
    context.setdefault("logo_src", _logo_data_uri())
    context.setdefault("doc_page_js", _doc_page_js_data_uri())
    context.setdefault("archivo_src", _font_data_uri("archivo.woff2"))
    context.setdefault("ibmplexsans_src", _font_data_uri("ibm-plex-sans.woff2"))
    context.setdefault("bodonimoda_src", _font_data_uri("bodoni-moda.woff2"))
    context.setdefault("onest_src", _font_data_uri("onest.woff2"))
    context.setdefault("neuropol_src", _font_data_uri("neuropol.woff2"))
    context.setdefault("venera_src", _venera_src())
    context.setdefault("gothamblack_src", _font_data_uri("gotham-black.woff2"))
    context.setdefault("gothambook_src", _font_data_uri("gotham-book.woff2"))
    context.setdefault("gothambold_src", _font_data_uri("gotham-bold.woff2"))
    html = _jinja_env.get_template(template_name).render(**context)
    _ensure_render_worker()
    result_q = _queue.Queue()
    skip = getattr(_req_tls, "skip", None)
    if skip is not None and skip():
        raise RenderSuperseded()
    _render_job_queue.put((html, out_path, result_q, skip))
    ok, payload = result_q.get()
    if not ok:
        raise payload
    return payload

def _render_html_to_pdf(html, out_path):
    """The actual Chromium work — ONLY ever called from the dedicated
    worker thread (_render_worker_loop above), never directly. See
    render_pdf()'s own docstring for why this split exists."""
    page = _get_page()
    try:
        # emulate_media("print") — page.pdf() itself always switches to print
        # CSS internally right before it rasterizes, but everything else
        # (our own page.evaluate() calls, including the photo-pan-fix
        # <script> that's part of the HTML itself) otherwise runs under
        # Chromium's default SCREEN media, which doc-page.js's own injected
        # `@page`/`@media print` rules (see that file) can make genuinely
        # differently-shaped from the real printed page — confirmed
        # directly: a photo-pan getBoundingClientRect() measured under
        # screen media gave a box ~1.77x narrower than the same element
        # under print media (158px vs 280px, same page/photo), enough to
        # visibly mis-place a photo that was pan-adjusted right at its
        # letterbox-gap extreme. Set BEFORE set_content, not after —
        # set_content() itself runs the page's own inline <script>s as
        # part of loading, so the photo-pan-fix script (which measures and
        # self-resolves synchronously against decoded photos) would already
        # be resolved under stale screen-media geometry by the time a
        # later emulate_media() call took effect, same class of bug as
        # calling it too late ever would be. Same underlying screen-vs-
        # print divergence already called out below for `ch`-based grid
        # metrics, just hitting a JS measurement instead of a pure-CSS one.
        page.emulate_media(media="print")
        page.set_content(html, wait_until="load")
        # Viewport-vs-print-page-width mismatch — a second, distinct
        # divergence from the screen-vs-print MEDIA one already handled
        # above (that one's about which CSS rules apply; this one's about
        # available LAYOUT WIDTH even once print rules already apply).
        # Playwright's page never had its viewport resized to match the
        # doc's own @page size doc-page.js injects — it stays whatever the
        # browser context's default viewport is (materially wider than an
        # A4/Letter page's real printed width). Chromium's page.pdf() does
        # its own dedicated print-layout pass at the TRUE paper width
        # regardless of that viewport, so the final PDF itself was never
        # actually wrong — but any window.__panReady-style <script> that
        # calls getBoundingClientRect() (see sololuce_datasheet.html's own
        # script) is measuring the WRONG-width screen-viewport layout, not
        # the one page.pdf() is about to produce, and can silently
        # disagree with the real output — confirmed directly, chasing an
        # RSPT/Application-Photo alignment bug: page.evaluate() reported
        # 0.0px misalignment while the real generated PDF's own native
        # vector coordinates showed an 11.25pt gap; re-running the exact
        # same template/data with the viewport pre-sized to the doc's true
        # printed pixel dimensions made page.evaluate() and the real PDF
        # agree, and independently confirmed (via the same vector-
        # coordinate check on content this resize never touches — Main
        # Product Photo's own box) that the resize changes nothing about
        # what page.pdf() actually renders; it only makes the measurement
        # trustworthy. Scoped behind the same window.__panReady existence
        # check as the wait below, for the same reason: most templates
        # have no post-layout JS measurement to correct in the first
        # place, so paying for a second full set_content() reload (needed
        # because a mid-flight viewport resize doesn't retroactively fix
        # the synchronous measurements __panReady's own script already
        # took while parsing at the old width) is only ever worth it for
        # the ones that do.
        needs_repaint = page.evaluate("typeof window.__panReady !== 'undefined'")
        if needs_repaint:
            page_px = page.evaluate("""() => {
                var dp = document.querySelector('doc-page');
                if (!dp) return null;
                function toPx(len){
                    var d = document.createElement('div');
                    d.style.cssText = 'position:absolute;visibility:hidden;width:' + len + ';height:' + len + ';';
                    document.body.appendChild(d);
                    var px = d.getBoundingClientRect().width;
                    document.body.removeChild(d);
                    return px;
                }
                return {w: Math.ceil(toPx(dp.pageWidth)), h: Math.ceil(toPx(dp.pageHeight))};
            }""")
            # The page object is reused across renders (see _get_page), so
            # after the first datasheet its viewport is already the right
            # size — and the measurements just taken are already the
            # trustworthy ones. Only resize + reload when it actually
            # changed; reloading unconditionally doubled the cost of every
            # datasheet preview (decoding every photo twice).
            vp = page.viewport_size or {}
            if (page_px and page_px.get("w") and page_px.get("h")
                    and (vp.get("width"), vp.get("height")) != (page_px["w"], page_px["h"])):
                page.set_viewport_size({"width": page_px["w"], "height": page_px["h"]})
                page.set_content(html, wait_until="load")
        # Was wait_until="networkidle" on both set_content() calls above —
        # measured directly (chasing a real "the preview feels slow"
        # report) at costing ~500ms per call for zero actual benefit: every
        # resource this app's templates use (logo, doc-page.js, every
        # @font-face, even user-picked photos — see _font_data_uri's own
        # docstring and render_pdf's own docstring) is inlined as a data:
        # URI specifically so there's no real network fetch to ever wait
        # for, which is exactly why networkidle's mandatory "500ms of no
        # network activity" quiet-window was pure dead time here rather
        # than protecting against anything. "load" only waits for the
        # page's own load event — real font-shaping/layout completion
        # still gets its own explicit, correct wait right below
        # (document.fonts.ready), which is the actual signal that matters
        # for `ch`-based grid metrics (see that comment, unchanged) — this
        # was never networkidle's job to begin with, confirmed directly:
        # screen-mode layout (after fonts had visibly settled) and print-
        # mode layout of the exact same HTML disagreed on column widths
        # widely enough to push a table's last two columns fully off the
        # page in print while screen showed all of them comfortably
        # fitting, well before this switch away from networkidle existed.
        page.evaluate("document.fonts.ready")
        # window.__panReady: sololuce_datasheet.html's own photo-pan-fix
        # <script> (see its comment there) — re-measures every pannable
        # photo's real rendered box + natural size and overwrites its
        # transform once loaded, since the Jinja-computed inline transform
        # alone can't reach an aspect-ratio-mismatch letterbox gap, only
        # zoom-created overflow. Waiting on it here is exactly why it's a
        # Promise in the first place — Playwright's page.evaluate() awaits
        # a returned Promise before continuing, same pattern as
        # document.fonts.ready above. `|| Promise.resolve()` because this
        # function is shared by every doc type's render — most templates
        # never define window.__panReady at all, and a bare `undefined`
        # would resolve immediately anyway, but the explicit fallback
        # keeps this line correct even if a future template defines a
        # non-Promise value under the same name by mistake.
        page.evaluate("window.__panReady || Promise.resolve()")
        # Real, confirmed bug fixed here — reported directly: "sometimes
        # the same draft is in 1 page and sometimes its 2 pages" for
        # byte-identical content. <doc-page>'s own header/footer height
        # measurement (--doc-hdr-h/--doc-ftr-h, which its print stylesheet
        # uses to reserve space at the top/bottom of every page — see
        # doc-page.js's own comment on .hdr-space) runs on a
        # requestAnimationFrame debounce, re-triggered again after
        # document.fonts.ready specifically because header text can
        # reflow once real fonts swap in. That's a DIFFERENT async signal
        # than the document.fonts.ready wait directly above, with no
        # ordering guarantee between them — so page.pdf() could fire
        # before that rAF-scheduled re-measurement has actually landed,
        # printing with the element's stale/starting 0px reservation
        # instead of the real header height, silently letting MORE
        # content fit onto page 1 than the header space it's actually
        # printed with allows. forceMeasure() is a synchronous escape
        # hatch from that debounce (see its own comment) — called here,
        # after fonts+panReady have both settled and right before the
        # snapshot, it forces the real, final measurement into place at
        # exactly the moment that matters, with no timing dependency left
        # to race at all.
        page.evaluate("document.querySelectorAll('doc-page').forEach(dp => dp.forceMeasure && dp.forceMeasure())")
        # prefer_css_page_size makes Playwright actually honor the @page
        # size doc-page.js injects (see that file's own module docstring)
        # instead of silently defaulting to US Letter — every template here
        # declares <doc-page size="a4">, so without this every "a4" document
        # this app generates was really coming out as Letter (612x792pt)
        # regardless of what the template said.
        page.pdf(path=out_path, print_background=True, prefer_css_page_size=True)
    except Exception:
        # Discard the page rather than reuse it after a failed render —
        # _get_page() normally keeps one tab alive across every call (see
        # its own docstring for why), but a page that broke mid-render is
        # a bad bet to hand back out on the next call. Closing it here
        # just means the next _get_page() call opens a fresh one instead
        # of reusing a possibly-wedged tab; the happy path below never
        # pays this cost.
        try:
            page.close()
        except Exception:
            pass
        _tls.page = None
        raise
    return out_path

def _clean_notes(v):
    """The form's Notes box: free text, one note per line. Blank lines and
    trailing spaces dropped; empty -> "" so the template prints nothing."""
    lines = [ln.rstrip() for ln in str(v or "").replace("\r", "").split("\n")]
    return "\n".join(ln for ln in lines if ln.strip())


def _plain_words(v):
    return " ".join(_html.unescape(re.sub(r"<[^>]*>", " ", str(v or ""))).split())


def item_locations(it):
    """The location names of a line item, blanks and repeats dropped."""
    out = []
    for name in it.get("locations") or []:
        name = _plain_words(name)
        if name and name.lower() not in {n.lower() for n in out}:
            out.append(name)
    return out


def group_same_items(items):
    """Quotation with locations on: the same light (description, type, unit,
    price) prints as one line, with the total quantity and every location."""
    out, seen = [], {}
    for it in items:
        it = {**it, "locations": item_locations(it)}
        desc = _plain_words(it.get("description")).lower()
        key = (desc, _plain_words(it.get("type")).lower(), str(it.get("unit") or "PCS").lower(), _f(it.get("price")))
        first = seen.get(key) if desc else None
        if first is None:
            seen[key] = it
            out.append(it)
            continue
        first["locations"] = item_locations({"locations": first["locations"] + it["locations"]})
        first["qty"] = _f(first.get("qty")) + _f(it.get("qty"))
        first["photo"] = first.get("photo") or it.get("photo")
    return out


def render_quotation_pdf(data, out_path, brand=None):
    """data keys: number, rev, date, project, area, company(customer name),
    customer_attn, customer_address, status, items[{type,description,unit,
    qty,price,photo}], discount{enabled,mode,value}, vat{enabled,mode,value},
    terms{delivery,payment,warranty}"""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    show_locs = bool(data.get("show_locations"))
    if show_locs:
        items_in = group_same_items(items_in)
    totals = compute_totals(items_in, data.get("discount"), data.get("vat"))
    vat_pct = totals["vat_pct"]

    rows = []
    for i, it in enumerate(items_in):
        qty = _f(it.get("qty"))
        price = _f(it.get("price"))
        amount = qty * price
        row_vat = amount * vat_pct / 100 if (totals["vat_enabled"] and vat_pct is not None) else None
        rows.append({
            "locations": [_html.escape(n) for n in it["locations"]] if show_locs else [],
            "no": str(i + 1).zfill(2),
            "type": it.get("type", ""),
            "desc": it.get("description", ""),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(qty),
            "price": money(price),
            "vat": money(row_vat) if row_vat is not None else "",
            "amount": money(amount),
            "photoUrl": it.get("photo") or "",
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    status = (data.get("status") or "Draft").strip()
    project = data.get("project", "")
    area = data.get("area", "")
    project_area = " · ".join(p for p in (project, area) if p)
    terms = data.get("terms") or {}

    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "customer": {
            "name": _company_html(data),
            "attn": data.get("customer_attn", ""),
            "address": data.get("customer_address", ""),
        },
        "qtn_number": data.get("number", ""),
        "rev": data.get("rev", "0"),
        "date": _fmt_date(data.get("date", "")),
        "project_area": project_area,
        "show_status": status.lower() != "none",
        "status": status,
        "items": rows,
        "vat_col_visible": totals["vat_enabled"] and vat_pct is not None,
        "vat_col_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "show_locations": show_locs,
        "subtotal": money(totals["subtotal"]),
        "discount_visible": totals["discount_enabled"],
        "discount_amount": money(totals["discount_amount"]),
        "price_after_discount": money(totals["price_after_discount"]),
        "vat_visible": totals["vat_enabled"],
        "vat_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "vat_amount": money(totals["vat_amount"]),
        "total": f"{cur} {money(totals['total'])}",
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
        "notes": _html.escape(_clean_notes(data.get("notes"))),
        "terms": {
            "delivery": terms.get("delivery") or "10-12 weeks",
            "payment": terms.get("payment") or "50% advance, 50% upon delivery",
            "warranty": terms.get("warranty") or "5 years warranty",
        },
    }
    return render_pdf("quotation.html", context, out_path)

def render_invoice_pdf(data, out_path, brand=None):
    """data keys: number, date, qtn_number, lpo_number, project, type,
    company(customer name), customer_block(plain text, \\n-separated —
    the same composed block app.py's customerBlockForXlsx()/the xlsx
    pipeline's _write_customer_block already use), items[{description,
    unit,qty,price,photo}], discount{enabled,mode,value},
    vat{enabled,mode,value}. Row/totals math mirrors render_quotation_pdf
    exactly (invoice.html visually matches quotation.html — see that
    template's own comments for the design tokens both share)."""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    totals = compute_totals(items_in, data.get("discount"), data.get("vat"))
    vat_pct = totals["vat_pct"]

    rows = []
    for i, it in enumerate(items_in):
        qty = _f(it.get("qty"))
        price = _f(it.get("price"))
        amount = qty * price
        row_vat = amount * vat_pct / 100 if (totals["vat_enabled"] and vat_pct is not None) else None
        rows.append({
            "no": str(i + 1).zfill(2),
            "desc": _plain_desc_html(it.get("description", "")),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(qty),
            "price": money(price),
            "vat": money(row_vat) if row_vat is not None else "",
            "amount": money(amount),
            "photoUrl": it.get("photo") or "",
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "bank": bank_info(brand),
        "customer_name": _company_html(data),
        "customer_lines": [ln for ln in (data.get("customer_block") or "").split("\n") if ln.strip()],
        "inv_number": data.get("number", ""),
        "qtn_number": data.get("qtn_number", ""),
        "lpo_number": data.get("lpo_number", ""),
        "project": data.get("project", ""),
        "type_": data.get("type", ""),
        "date": _fmt_date(data.get("date", "")),
        "items": rows,
        "vat_col_visible": totals["vat_enabled"] and vat_pct is not None,
        "vat_col_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "subtotal": money(totals["subtotal"]),
        "discount_visible": totals["discount_enabled"],
        "discount_amount": money(totals["discount_amount"]),
        "price_after_discount": money(totals["price_after_discount"]),
        "vat_visible": totals["vat_enabled"],
        "vat_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "vat_amount": money(totals["vat_amount"]),
        "total": f"{cur} {money(totals['total'])}",
        # Was left blank (copied from the old xlsx template's handwritten
        # cell), so a Tax Invoice never showed Amount in Words. Edy
        # 2026-12-04: it should always be filled, like the Quotation.
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
    }
    return render_pdf("invoice.html", context, out_path)

def render_delivery_order_pdf(data, out_path, brand=None):
    """data keys: number, date, project, lpo_number, company(customer
    name), customer_block(plain text), items[{description,unit,lpo_qty,
    prev_delivery,delivered,photo}], optional status (Draft/Delivered/
    Partial/None — matches the "Company Templates Rebuild" design
    handoff's own enum, see delivery_order.html). Unit has its own column
    before LPO Qty (Edy, 2026-12-18: "we need to see clearly that there is
    a unit"); it used to be dropped, so 7.5 MTR printed as 7.5. Status defaults to hidden: the app has no DO status concept
    yet, so an absent `status` key changes nothing about what today's
    callers produce — this only activates once/if a caller starts
    passing one."""
    items_in = data.get("items", []) or []

    def _num_or_blank(v):
        return num_display(v) if v not in (None, "") else ""

    rows = []
    for i, it in enumerate(items_in):
        rows.append({
            "no": str(i + 1).zfill(2),
            "desc": _plain_desc_html(it.get("description", "")),
            "lpo_qty": _num_or_blank(it.get("lpo_qty")),
            "prev_delivery": _num_or_blank(it.get("prev_delivery")),
            "delivered": _num_or_blank(it.get("delivered")),
            # Sample DO: one quantity column (the qty handed over)
            "qty": _num_or_blank(it.get("qty") if it.get("qty") not in (None, "") else (it.get("delivered") or it.get("lpo_qty"))),
            "unit": (it.get("unit") or "PCS"),
            "photoUrl": it.get("photo") or "",
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    status = (data.get("status") or "").strip()
    sample = data.get("sample") or {}
    if sample and not isinstance(sample, dict):
        sample = {"return_by": ""}
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "customer_name": _company_html(data),
        "customer_lines": [ln for ln in (data.get("customer_block") or "").split("\n") if ln.strip()],
        "do_number": data.get("number", ""),
        "lpo_number": data.get("lpo_number", ""),
        "project": data.get("project", ""),
        "date": _fmt_date(data.get("date", "")),
        "items": rows,
        "show_status": bool(status) and status.lower() != "none",
        "status": status,
        # Sample DO (app.py Samples): same DO, titled SAMPLE, with a
        # Return By date and a returnable-samples note instead of LPO.
        "sample": bool(sample),
        "return_by": _fmt_date(sample.get("return_by", "")) if sample.get("return_by") else "",
        "sample_purpose": _html.escape(str(sample.get("purpose", "") or "")),
        "sample_notes": _html.escape(str(sample.get("notes", "") or "")),
        "sample_given_by": _html.escape(str(sample.get("given_by", "") or "")),
        "notes": _html.escape(_clean_notes(data.get("notes"))),
    }
    return render_pdf("delivery_order.html", context, out_path)

def render_proforma_invoice_pdf(data, out_path, brand=None):
    """New doc type, ported straight from the "Company Templates Rebuild"
    design handoff's Proforma Invoice.dc.html (PI) — a UAE-trading-industry
    standard document generated from an approved Quotation, ahead of the
    real Delivery Order/Tax Invoice, mainly for advance-payment/export
    reference (see the "Generate ▾" menu on a Quotation's All Docs row).
    Unlike Quotation/Tax Invoice, the real design file has no discount row
    and no per-item `type` column — Subtotal/VAT 5%/Total only, VAT always
    shown (not conditionally hidden) — so this intentionally does NOT
    reuse render_quotation_pdf's row/discount shape.
    data keys: number, date, qtn_number, valid_until, company(customer
    name), customer_block(plain text), project, items[{description,unit,
    qty,price,photo}], vat{enabled,mode,value} (defaults to UAE's
    standard 5% if omitted), optional status (Draft/Sent/Accepted/None,
    defaults to "Sent" per the design)."""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    vat_cfg = data.get("vat") or {"enabled": True, "mode": "percent", "value": 5}
    totals = compute_totals(items_in, data.get("discount"), vat_cfg)
    vat_pct = totals["vat_pct"] if totals["vat_pct"] is not None else 5

    rows = []
    for i, it in enumerate(items_in):
        qty = _f(it.get("qty"))
        price = _f(it.get("price"))
        amount = qty * price
        row_vat = amount * vat_pct / 100
        rows.append({
            "no": str(i + 1).zfill(2),
            "desc": _plain_desc_html(it.get("description", "")),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(qty),
            "price": money(price),
            "vat": money(row_vat),
            "amount": money(amount),
            "photoUrl": it.get("photo") or "",
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    status = (data.get("status") or "Sent").strip()
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "bank": bank_info(brand),
        "customer_name": _company_html(data),
        "customer_lines": [ln for ln in (data.get("customer_block") or "").split("\n") if ln.strip()],
        "project": data.get("project", ""),
        "pi_number": data.get("number", ""),
        "qtn_number": data.get("qtn_number", ""),
        "date": _fmt_date(data.get("date", "")),
        "valid_until": _fmt_date(data.get("valid_until", "")) if data.get("valid_until") else "",
        "items": rows,
        "subtotal": money(totals["subtotal"]),
        "vat_total": money(totals["vat_amount"]),
        "discount_visible": totals["discount_enabled"],
        "discount_amount": money(totals["discount_amount"]),
        "price_after_discount": money(totals["price_after_discount"]),
        "total": f"{cur} {money(totals['total'])}",
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
        "show_status": status.lower() != "none",
        "status": status,
    }
    return render_pdf("proforma_invoice.html", context, out_path)

def render_payment_receipt_pdf(data, out_path, brand=None):
    """New doc type "RV", ported from the design handoff's Payment
    Receipt.dc.html — generated from a Tax Invoice's own data (see the
    "Generate ▾" menu on an Invoice's All Docs row), for the payment
    actually received against it. The real design has no line-item table
    at all — just one Amount Received panel and an "Applied To" allocation
    table — so the total is computed from the source invoice's items/vat
    (same compute_totals() math every other renderer uses) rather than
    trusting a precomputed string passed in.
    data keys: number, date, payment_method, reference, company(payer
    name), customer_block(plain text), project, items[{qty,price}] (used
    only to compute the total actually received), vat{enabled,mode,value},
    invoice_number, invoice_date, optional status (Received/Cleared/
    Pending/None, defaults to "Received"). The real design hardcodes the
    status pill green regardless of which of those four values is chosen
    (a receipt reads as inherently positive-toned) — ported faithfully,
    not invented."""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    totals = compute_totals(items_in, None, data.get("vat") or {"enabled": True, "mode": "percent", "value": 5})
    total_str = f"{cur} {money(totals['total'])}"

    allocations = [{
        "inv": data.get("invoice_number", ""),
        "date": _fmt_date(data.get("invoice_date", "")),
        "invAmount": money(totals["total"]),
        "applied": money(totals["total"]),
        "rowStyle": "background:#ffffff;",
    }] if data.get("invoice_number") else []

    status = (data.get("status") or "Received").strip()
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "customer_name": _company_html(data),
        "customer_lines": [ln for ln in (data.get("customer_block") or "").split("\n") if ln.strip()],
        "project": data.get("project", ""),
        "receipt_number": data.get("number", ""),
        "date": _fmt_date(data.get("date", "")),
        "payment_method": data.get("payment_method", ""),
        "reference": data.get("reference", ""),
        "total": total_str,
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
        "allocations": allocations,
        "outstanding_balance": f"{cur} 0.00",
        "show_status": status.lower() != "none",
        "status": status,
        "status_color": "#1f7a54",
    }
    return render_pdf("payment_receipt.html", context, out_path)

def render_credit_note_pdf(data, out_path, brand=None):
    """New doc type "CN", ported from the design handoff's Credit
    Note.dc.html — generated from a Tax Invoice's own data (see the
    "Generate ▾" menu on an Invoice's All Docs row). Unlike DO/INV/PI,
    the credited items and the reason genuinely can't be inferred from
    the source invoice alone (a credit is a deliberate, partial
    correction) — the caller (see runRowGenerate's 'CN' case in app.py)
    collects the reason from the user first; items default to the full
    invoice unless the caller trims them.
    data keys: number, date, against_invoice, invoice_date, company
    (customer name), customer_block(plain text), project, items[{
    description,unit,qty,price,photo}], vat{enabled,mode,value}, reason
    (free text), optional status (Draft/Issued/Applied/None, defaults to
    "Issued")."""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    totals = compute_totals(items_in, None, data.get("vat") or {"enabled": True, "mode": "percent", "value": 5})
    vat_pct = totals["vat_pct"] if totals["vat_pct"] is not None else 5

    rows = []
    for i, it in enumerate(items_in):
        qty = _f(it.get("qty"))
        price = _f(it.get("price"))
        amount = qty * price
        row_vat = amount * vat_pct / 100
        rows.append({
            "no": str(i + 1).zfill(2),
            "desc": _plain_desc_html(it.get("description", "")),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(qty),
            "price": money(price),
            "vat": money(row_vat),
            "amount": money(amount),
            "photoUrl": it.get("photo") or "",
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    status = (data.get("status") or "Issued").strip()
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "customer_name": _company_html(data),
        "customer_lines": [ln for ln in (data.get("customer_block") or "").split("\n") if ln.strip()],
        "project": data.get("project", ""),
        "cn_number": data.get("number", ""),
        "date": _fmt_date(data.get("date", "")),
        "against_invoice": data.get("against_invoice", ""),
        "invoice_date": _fmt_date(data.get("invoice_date", "")),
        "items": rows,
        "subtotal": money(totals["subtotal"]),
        "vat_total": money(totals["vat_amount"]),
        "total": f"{cur} {money(totals['total'])}",
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
        "reason": data.get("reason", ""),
        "show_status": status.lower() != "none",
        "status": status,
    }
    return render_pdf("credit_note.html", context, out_path)

def _photo_ctx(data, key):
    """Each photo slot carries zoom/x/y (CSS translate()+scale(), for pan/zoom
    within its mask — see photo_cell's own comment in sololuce_datasheet.html
    for the translate math) and mask (the box-inset %, user-adjustable — used
    to be a hardcoded 70 for all three). Defaults reproduce the original
    fixed centered/cropped-at-70% look for old drafts saved before this existed.

    placeholder is the "show a dashed box + name here when this slot has no
    photo yet" checkbox (app.py's CAT_IMG[slot].placeholder, one per slot) —
    defaults to True (today's long-standing look) when absent, so a draft
    saved before this checkbox existed renders exactly as it always has,
    and the user only ever has to touch it to turn a slot OFF."""
    return {
        key: data.get(key) or "",
        f"{key}_zoom": data.get(f"{key}_zoom") or 1,
        f"{key}_x": data.get(f"{key}_x") if data.get(f"{key}_x") is not None else 50,
        f"{key}_y": data.get(f"{key}_y") if data.get(f"{key}_y") is not None else 50,
        f"{key}_mask": data.get(f"{key}_mask") or 100,
        f"{key}_placeholder": data.get(f"{key}_placeholder", True),
    }

# Bolds "by request" wherever it appears in the note text (case-insensitive)
# — covers the default note ("...available by request.") and any custom note
# a user types containing the same phrase — without requiring the note
# textarea itself to hold raw HTML (it's plain text; the user would otherwise
# see literal <b> tags while editing). Safe to do unconditionally: this
# template's Jinja environment has autoescape off (see _jinja_env), same as
# every other rich-text-from-plain-field spot in this app (e.g. QTN2's own
# Attn/Address boxes), so the inserted tag renders as real bold, not escaped
# text.
_BY_REQUEST_RE = re.compile(r"by request", re.I)
def _bold_by_request(text):
    return _BY_REQUEST_RE.sub(lambda m: f"<b>{m.group(0)}</b>", text) if text else text

# Datasheet footer shows the bare domain, no "www." — scoped to this one
# call site (not BRAND_WEBSITE itself) since other doc types' own templates
# still expect the full "www.sololucelightings.com" form.
_WWW_RE = re.compile(r"^www\.", re.I)
def _strip_www(url):
    return _WWW_RE.sub("", url or "")

# Sololuce Datasheet Description's own persistent, whole-paragraph
# typography toolbar (app.py's #cat-desc-toolbar / CAT_DESC_STYLE) — a
# saved style object, not per-character rich text (see that toolbar's own
# comment for why). Defaults here MUST match sololuce_datasheet.html's
# description block's original hardcoded values exactly, so a document
# saved before this feature existed (data has no "description_style" key
# at all) renders pixel-identical to before.
_DESC_STYLE_DEFAULT = {"bold": False, "italic": False, "underline": False,
                       "uppercase": False, "align": "justify",
                       "letterSpacing": 0, "lineHeight": 1.5}

def _description_style_css(style):
    s = {**_DESC_STYLE_DEFAULT, **(style or {})}
    return (
        f"font-weight:{'700' if s['bold'] else '400'};"
        f"font-style:{'italic' if s['italic'] else 'normal'};"
        f"text-decoration:{'underline' if s['underline'] else 'none'};"
        f"text-transform:{'uppercase' if s['uppercase'] else 'none'};"
        f"text-align:{s['align'] if s['align'] in ('left', 'center', 'justify') else 'justify'};"
        f"letter-spacing:{s['letterSpacing']}px;"
        f"line-height:{s['lineHeight']};"
    )

# Glues a number to a trailing unit so e.g. "100*50 mm" can't wrap into an
# orphaned "mm" on its own line in the Ordering Table's narrow columns.
# Applied here (not just at typing time in the frontend) so it also fixes
# values saved before this normalization existed — those still have a plain
# space baked into the stored string, which a JS input-side fix alone could
# never retroactively reach.
#
# Originally glued with an actual U+00A0 NO-BREAK SPACE character instead of
# a CSS no-wrap span. Byte-verified correct on disk (Â , valid UTF-8
# for U+00A0) and confirmed to render fine in a generic sans-serif font —
# but confirmed, via a direct render+pixel-crop check, to make this
# template's self-hosted Gotham webfont specifically DROP the unit that
# follows it in Chromium's print pipeline ("1500 lm" printed as bare
# "1500", the "lm" simply never drawn — not a wrap, not a glyph swapped for
# tofu, just gone) even though the exact same "lm" text renders correctly
# elsewhere in the same PDF when preceded by a plain U+0020 space. Whatever
# Gotham's own kerning/ligature table is doing with that specific pairing, a
# CSS `white-space:nowrap` span gets the identical "never wrap here" result
# without depending on this font having a working glyph for it, so that's
# the fix rather than hunting for a different special-space character that
# might just fail the same way. Returns Markup (the template renders
# cell.first/cell.rest with `|safe`) since escaping now has to happen here,
# before the nowrap span's own HTML is added — any user-typed HTML-special
# character elsewhere in the value still gets escaped exactly as Jinja2's
# own autoescaping would have done.
_ORD_UNIT_RE = re.compile(r"(\d)\s+(mm|lm|W|V|K|deg|°)$")
def _ord_glue_unit(text):
    escaped = str(escape(text or ""))
    return Markup(_ORD_UNIT_RE.sub(lambda m: m.group(1) + '<span style="white-space:nowrap"> ' + m.group(2) + '</span>', escaped))

# Cell text: font-size:9px, line-height:1.3 (sololuce_datasheet.html's own
# data-cell CSS) -> each line is 9*1.3=11.7px tall, converted px->pt at
# 0.75pt/px (96dpi->72pt, the same conversion used throughout this file's
# own width calibration comments) since every other size on this page is
# pt-based. Deliberately does NOT add the cell's own 3px+3px padding on
# top — CSS min-height applies to the CONTENT box only under this
# template's default box-sizing:content-box, so the browser already adds
# that padding on top of whatever min-height is set, same as it does for
# a row's own natural (non-minimum) content-driven height. Adding padding
# into this constant too double-counted it — confirmed directly: a row
# already exactly at the 2-line standard grew anyway when Align Rows was
# toggled on, because the applied min-height was quietly larger than the
# row's own real height by exactly one padding's worth.
_ORD_LINE_HEIGHT_PT = 9 * 1.3 * 0.75

def _ord_row_min_height_pt(rows):
    """The "Align Rows" button's own height target: NOT the tallest row in
    the table (that would make every short row balloon out to match one
    rare outlier — confirmed against a real example, only 1 of 8 real rows
    in a real datasheet needed 3 lines anywhere, the other 7 all topped
    out at 2) and NOT a hardcoded line count either (fragile — breaks the
    moment a product's own data shape differs). Instead: the MODE — the
    line count most of this table's own rows actually need — confirmed
    directly to land on exactly the same value a human reviewer picked by
    eye ("keep the standard the same as the 21W row") when checked against
    real data, since a "normal" row for a given product is, definitionally,
    whatever most of its own rows already look like.
    This is a MINIMUM (CSS min-height, not a fixed height or max-height) —
    a row needing MORE than the mode (like this same real example's 5W row,
    3 lines from Ring+Diffuser) still renders every line; only rows already
    AT OR BELOW the mode get pulled up to it. No content is ever hidden or
    compressed by this — see the docstring on build_ordering_table's own
    align_rows param for why that matters here specifically."""
    if not rows:
        return 0.0
    row_line_counts = []
    for row in rows:
        line_count = max((1 + len(cell.get("rest") or []) for cell in row), default=1)
        row_line_counts.append(line_count)
    standard_lines = Counter(row_line_counts).most_common(1)[0][0]
    return standard_lines * _ORD_LINE_HEIGHT_PT

def _finish_label_layout(label):
    """Finish Colors caption under each swatch: at most 2 lines, never broken
    inside a word ("Champagne Gold" used to wrap as Champ/agne/Gold). Words
    are split into the two most even lines; a line longer than ~11 chars
    gets a smaller font instead of wrapping again, so any future name still
    fits in 2 lines."""
    words = str(label or "").split()
    if not words:
        return {"label_lines": [], "label_font": 7}
    if len(words) == 1:
        lines = words
    else:
        best = None
        for i in range(1, len(words)):
            a, b = " ".join(words[:i]), " ".join(words[i:])
            score = max(len(a), len(b))
            if best is None or score < best[0]:
                best = (score, [a, b])
        lines = best[1]
    longest = max(len(l) for l in lines)
    font = 7 if longest <= 11 else max(5, round(7 * 11 / longest, 2))
    return {"label_lines": lines, "label_font": font}


_DIM_RE = re.compile(r"\d+(?:\.\d+)?(?:\s*[x\u00d7*X]\s*\d+(?:\.\d+)?)+")
_SIZE_STD_LABELS = ("size(\u00f8\u00d7h)", "size(l\u00d7w\u00d7h)", "size")


def size_header_for(label, values):
    """The Size column's header follows what was typed: a size with 3
    numbers (85*85*53 mm) is L×W×H, one with 2 (Ø120×60) is Ø×H. Only the
    standard Size labels are switched, a custom-typed header is kept. Mixed
    rows get "Ø×H / L×W×H"."""
    if _norm_spec_label(label) not in _SIZE_STD_LABELS:
        return label
    kinds = set()
    for v in values or []:
        counts = [len(re.findall(r"\d+(?:\.\d+)?", m)) for m in _DIM_RE.findall(str(v or ""))]
        if counts:
            kinds.add("lwh" if max(counts) >= 3 else "dh")
    if kinds == {"lwh"}:
        return "Size (L\u00d7W\u00d7H)"
    if kinds == {"dh"}:
        return "Size (\u00d8\u00d7H)"
    if kinds:
        return "Size (\u00d8\u00d7H / L\u00d7W\u00d7H)"
    return label


def column_header(col):
    """A column's printed header. Text the user typed inside the ( ) of Size
    or Cut Out (`dim`, Edy 2026-12-25) is printed as it is; otherwise Size
    follows its values. Mirrors catOrdHeaderOf in app.py."""
    label = col.get("label", "")
    dim = re.sub(r"[()<>]", "", str(col.get("dim") or "")).strip()
    key = _norm_spec_label(label)
    if dim and (key.startswith("size") or key == "cutout"):
        return "%s (%s)" % (re.sub(r"\s*\(.*$", "", label), dim)
    return size_header_for(label, col.get("values"))


# The printed Ordering Table is this wide, and a cell keeps 6.2px on each
# side of its text (sololuce_datasheet.html) plus the 1px column line.
ORD_TABLE_PX = 696
_ORD_CELL_PX = 6.2 * 2 + 1
# The column template (Edy, 2026-12-23): these columns hold short values on
# nearly every product, so each has one standard width, wide enough for the
# sample here, and looks the same on every datasheet. Longer values still
# widen it. All other columns follow what the user typed.
ORD_STANDARD_SAMPLES = {
    "modelno.": "SLMAXS", "modelno": "SLMAXS", "power": "2*15W",
    "ledlayout": "25 LEDs", "eyelayout": "25 Eyes", "headlayout": "25 Heads",
    "modulelayout": "12 Modules", "cct": "2700K", "beamangle": "120\u00b0",
    "inputvoltage": "220-240V", "lumen": "1500lm",
}
_ORD_BREAK_RE = re.compile(r"\s+|(?<=-)(?=[^\W\d])")   # where the browser may start a new line
_gotham_widths = None


def _text_px(text, size, bold=False):
    """Printed width of text in Gotham, from the font's own letter widths."""
    global _gotham_widths
    if _gotham_widths is None:
        with open(os.path.join(FONTS_DIR, "gotham-widths.json"), encoding="utf-8") as f:
            _gotham_widths = json.load(f)
    table = _gotham_widths["bold" if bold else "book"]
    return size * sum(table.get(ch, .7) for ch in text)


def _share_out(widths, floors, total):
    """Take what is over `total` from each width's room above its floor."""
    over, room = sum(widths) - total, sum(widths) - sum(floors)
    if over <= 0 or room <= 0:
        return widths
    k = min(1, over / room)
    return [w - (w - f) * k for w, f in zip(widths, floors)]


def ordering_column_widths(labels, col_values, bold_flags, merged_idxs, manual):
    """Column widths in px, adding up to ORD_TABLE_PX. Standard columns
    (ORD_STANDARD_SAMPLES) take their standard width, the rest take what
    their longest value needs, and the free space is shared evenly between
    the rest. A crowded table first wraps long values between words, then
    narrows the standard columns. If even the longest words don't fit,
    fitOrdTable in the template makes the table's text a little smaller."""
    need, want, flexible = [], [], []
    for i, label in enumerate(labels):
        words = [_text_px(w, 11, True) for w in label.split()]
        longest_word = longest_line = max(words, default=0)
        for raw in col_values[i]:
            parts = str(raw or "").split("\n")
            if bold_flags[i]:
                rest = parts[1:]
                # a row prints its second part on one line, a shared cell one line each
                lines = [(parts[0], True)] + [(l, False) for l in (rest if i in merged_idxs else [" ".join(rest)])]
            else:
                lines = [(" ".join(parts), False)]
            for line, bold in lines:
                longest_line = max(longest_line, _text_px(line, 9, bold))
                code = bold and _norm_spec_label(label) in ("modelno.", "modelno")
                for word in (line.split() if code else _ORD_BREAK_RE.split(line)):
                    longest_word = max(longest_word, _text_px(word, 9, bold))
        sample = ORD_STANDARD_SAMPLES.get(_norm_spec_label(label))
        if sample:
            longest_line = max(longest_line, _text_px(sample, 9, bold_flags[i] and _norm_spec_label(label) != "cct"))
        need.append(longest_word + _ORD_CELL_PX + 1)   # +1: browsers round to whole px
        width = manual[i]
        by_hand = isinstance(width, (int, float)) and width > 0
        want.append(max(need[i], width) if by_hand else longest_line + _ORD_CELL_PX + 1)
        flexible.append(not sample and not by_hand)
    if not want:
        return []
    free = ORD_TABLE_PX - sum(want)
    if free > 0:
        # evenly, but at most 40px each: a table with few columns grows as a whole
        extra = min(40, free / flexible.count(True)) if any(flexible) else 0
        want = [w + extra if f else w for w, f in zip(want, flexible)]
    else:
        want = _share_out(want, [n if f else w for n, w, f in zip(need, want, flexible)], ORD_TABLE_PX)
        want = _share_out(want, need, ORD_TABLE_PX)
    scale = ORD_TABLE_PX / sum(want)
    return [round(w * scale, 2) for w in want]


def build_ordering_table(raw_cols, align_rows=False, manual_widths=False):
    """Shared by render_datasheet_pdf (below) and the /api/cat-ordering-widths
    route (app.py) that feeds the sidebar's draggable column-width widget —
    single source of truth for the auto-weight algorithm so the widget's
    "what the auto width would be" never drifts from what the PDF actually
    renders. raw_cols: ordering_columns [{label, values: [text, ...]},
    optionally "width": <px the user dragged the column to>], used only with
    manual_widths. Widths saved before 2026-12-23 were on another scale and
    are left out: every column then follows the template (see
    ordering_column_widths).
    align_rows: the "Align Rows" button's own toggle (per explicit
    request — "auto align the crafting boxes... row alignment/baseline").
    A row's own height is otherwise sized purely to its own tallest cell
    (default CSS Grid behavior for a shared grid, see col_template's own
    comment on why every row lives in ONE grid), so a row where every
    field happens to be short renders visibly shorter than a row that
    needed a 3-line cell — real, not a bug, but reads as an uneven table
    when several rows are all short and only one or two are genuinely
    tall. This computes a per-cell CSS min-height (not a hard cap — see
    _ord_row_min_height_pt's own docstring for why a cap would risk
    hiding real content) baked into every DATA cell (never the header
    row), pulling short rows UP to a shared "standard" height without
    ever compressing a genuinely-tall row's own content."""
    labels = [column_header(c) for c in raw_cols]
    col_values = [c.get("values") or [] for c in raw_cols]
    # CCT and Beam Angle print as ONE shared cell spanning every data row,
    # not one value per row like every other column — per explicit
    # request: a customer reading the printed sheet could easily read the
    # normal one-cell-per-row layout as "this row's Power only comes in
    # this row's CCT/Beam Angle", when in reality every value listed for
    # these two columns is available across every Power/Size variant, not
    # paired row-by-row. Just hiding the cell borders (tried first, in
    # discussion) wouldn't actually fix that — the values would still sit
    # row-aligned directly across from specific Power rows, which is what
    # implies the pairing, border or no border. A real spanning cell (see
    # `merged` below, and grid-row/grid-column in the template) reads
    # unambiguously as "these apply across the board" instead. Matched by
    # label (same normalize+compare the front end's own
    # isCatOrdCctColumn/isCatOrdBeamAngleColumn use), not a fixed column
    # index — this table's column order is fully user-configurable, and
    # only these two get this treatment, every other column (including
    # ones that might happen to repeat the same value on every row too)
    # keeps printing one-per-row exactly as before, per explicit scope.
    merge_col_idxs = {i for i, lbl in enumerate(labels)
                      if _norm_spec_label(lbl) in ("cct", "beamangle", "inputvoltage", "controls", "finishoptions", "options") or is_lamp_label(lbl)}
    # Cut Out is a plain dimension spec, not a code+description pair like
    # CCT/Controls/Size/Finish Options — bolding its one and only line never
    # had anything to visually contrast against, so it's excluded here
    # rather than sharing every other column's bold-first-line treatment.
    # Lumen is excluded for the same reason once it holds more than one
    # line (one figure per Luminare Efficacy grade, see
    # recomputeCatSpecialOrdColumns in app.py) — those lines are peers, not
    # a code+description pair, so bolding only the first one read as an
    # arbitrary distinction between two equally-important numbers.
    bold_flags = [c.get("label", "").strip() not in ("Cut Out", "Lumen") for c in raw_cols]
    # Row count comes from the per-row columns only — a merged column
    # (CCT/Beam Angle/Finish Options/Options) prints all its values in one
    # shared cell, so its value count must not add empty rows below the
    # real variants (9 finish colours used to stretch a 6-row table to 9).
    row_cols = [v for i, v in enumerate(col_values) if i not in merge_col_idxs]
    max_rows = max((len(v) for v in (row_cols or col_values)), default=0)
    rows = []
    for i in range(max_rows):
        row = []
        for c_idx, (vals, bold) in enumerate(zip(col_values, bold_flags)):
            if c_idx in merge_col_idxs:
                continue  # rendered once, merged — see `merged` below, not per-row
            raw = vals[i] if i < len(vals) else ""
            lines = [_ord_glue_unit(l) for l in str(raw or "").split("\n")]
            # col_index (0-based, true position among ALL columns, merged
            # ones included) is what the template uses to tell "is this
            # really the last column" for its right-border — loop.last
            # within this row's own (now possibly shorter) cell list would
            # answer that wrong whenever a merged column comes after this
            # one, since this row's array skips it entirely above.
            row.append({"first": lines[0], "rest": lines[1:], "bold": bold, "col_index": c_idx,
                        "code": _norm_spec_label(labels[c_idx]) in ("modelno.", "modelno")})   # never split a model code
        # align_spacer: whether a bold-less cell (Cut Out/Lumen) in THIS row
        # should reserve the blank spacer line that pushes its value onto
        # line 2 (see the template's own comment on this). Only when the
        # row actually HAS a taller sibling to align with — some bold cell
        # here genuinely shows a 2-line code+description — not unconditionally
        # for every row: a real product found live left every bold column
        # (Model No., Size, CCT...) blank and only filled Power/Lumen, so no
        # cell in any row was ever 2 lines to begin with; reserving the
        # spacer anyway added 1 dead line to all 6 rows for nothing to align
        # against, enough extra height to push the whole Ordering Table onto
        # a second page. Computed once per row (not per cell) since it's a
        # row-wide question — does ANY cell here need the second line — not
        # a per-cell one.
        # A row with nothing in any per-row cell is a leftover blank variant
        # (e.g. from when finish colours were one per row) — don't print it.
        if all(not "".join([c["first"]] + c["rest"]).strip(" -\u2014") for c in row):
            continue
        row_needs_second_line = any(c["bold"] and c["rest"] for c in row)
        for cell in row:
            if not cell["bold"]:
                cell["align_spacer"] = row_needs_second_line
        rows.append(row)
    # Shared size (Edy, 2026-12-08): a Size / Cut Out cell left blank under
    # a filled one means "same as the row above" (several wattages share one
    # housing). Such a cell inherits the value above and is flagged
    # `inherited`; the template prints it as a faded grey copy (Edy picked
    # this over a bracket line or a plain repeat; the old SAME tag is gone).
    def _blank(c):
        return not "".join([c["first"]] + c["rest"]).strip(" -\u2014")
    for pos in range(len(rows[0]) if rows else 0):
        key = _norm_spec_label(labels[rows[0][pos]["col_index"]])
        if not (key.startswith("size") or key == "cutout"):
            continue
        for r in range(1, len(rows)):
            cell, above = rows[r][pos], rows[r - 1][pos]
            if _blank(cell) and not _blank(above):
                cell["first"], cell["rest"] = above["first"], list(above["rest"])
                cell["inherited"] = True
    # an inherited 2-line size makes its row taller, so redo the Cut Out /
    # Lumen spacer for every row
    for row in rows:
        two = any(c["bold"] and c["rest"] for c in row)
        for c in row:
            if not c["bold"]:
                c["align_spacer"] = two
    # The merged cell itself: one shared cell per merged column, spanning
    # every data row (grid-row in the template) — its own DISTINCT values
    # only (first-seen order, never repeated), since the whole point is
    # showing what's available, not how many rows happen to repeat it.
    merged = []
    for c_idx in sorted(merge_col_idxs):
        seen = []
        for raw in col_values[c_idx]:
            raw = (raw or "").strip()
            if raw and raw not in seen:
                seen.append(raw)
        options = []
        special = _norm_spec_label(labels[c_idx]) == "cct"
        if special:   # temperatures first, special colors under a line
            seen.sort(key=cct_is_special)
        for raw in seen:
            lines = [_ord_glue_unit(l) for l in raw.split("\n")]
            options.append({"first": lines[0], "rest": lines[1:],
                            "line_above": bool(special and options and cct_is_special(raw)
                                               and not cct_is_special(seen[len(options) - 1]))})
        # col is 1-based (CSS grid-column line numbering) — matches
        # col_template's own track order below, position c_idx+1.
        # "options", not "items" — a dict's own .items() bound method
        # shadows a same-named "items" key under Jinja's getattr-first `.`
        # attribute resolution (confirmed directly: {% for x in m.items %}
        # raised "'builtin_function_or_method' object is not iterable"),
        # so the key needs a name that isn't also a dict method.
        merged.append({"col": c_idx + 1, "options": options})
    # Widths in px of the printed table (they add up to ORD_TABLE_PX), see
    # ordering_column_widths. A width the user dragged stays, but never
    # narrower than the longest word in that column.
    col_weights = ordering_column_widths(
        labels, col_values, bold_flags, merge_col_idxs,
        [c.get("width") if manual_widths else None for c in raw_cols])
    label_objs = [{"text": t, "weight": w} for t, w in zip(labels, col_weights)]
    for row in rows:
        for cell in row:
            # cell["col_index"] (set above), not enumerate(row) — a row's
            # own cell list now skips merged columns entirely, so its
            # position in THIS list no longer matches its true column
            # position once any column before it is merged.
            cell["weight"] = col_weights[cell["col_index"]]
    for m in merged:
        m["weight"] = col_weights[m["col"] - 1]
    # Grid tracks: plain percentages, not `fr` and not `ch`. Three earlier
    # attempts each broke a different way — worth recording since it's not
    # an obvious choice at first glance:
    #   `minmax(min-content, Nfr)` — the obviously "correct" one: never
    #   shrink a column below what its own content needs. Backfires on a
    #   real, densely-filled table: min-content is a HARD floor, and once
    #   the SUM of every column's min-content (across a dozen-plus columns
    #   and every row sharing this one grid — see "ONE grid spanning
    #   header + every row" below) exceeds the table's actual width, the
    #   grid has no choice but to grow past its container to honor that
    #   floor, silently overflowing past the rounded-corner wrapper's
    #   overflow:hidden — every column pinned at its own min-content
    #   regardless of fr weight (confirmed: two renders with different fr
    #   values for the same column produced byte-identical column widths,
    #   because neither had any spare space left to redistribute).
    #   `minmax(0, Nfr)` — never overflows, but nothing stops an
    #   individual track shrinking below its own header word's width, so
    #   short single-word labels ("Model", "Power", "Beam") got broken
    #   mid-letter under pressure.
    #   `minmax(Nch, Nfr)` — bounded and predictable in THEORY (N
    #   characters at this font's width, using the same weight number
    #   col_weights already computes) — until confirmed directly that
    #   Chromium's print pipeline resolves `ch` measurably differently
    #   than screen for this self-hosted font: identical HTML, screen
    #   layout fit all 12 columns with room to spare, print pushed the
    #   last two off the page entirely. Whatever the exact cause, `ch` is
    #   a font-metric-dependent unit and print vs. screen metrics
    #   evidently aren't guaranteed to agree.
    # A plain percentage has none of these failure modes: it's pure
    # arithmetic (each column's share of the weight total), identical in
    # every rendering context because there's no content- or font-
    # dependent measurement involved in resolving it at all, and the
    # percentages are computed to sum to exactly 100% by construction, so
    # the table can neither overflow nor leave a gap. `overflow-wrap` on
    # the label/cell text in the template is what protects an individual
    # column that ends up too narrow for its own content — no longer a
    # rare last-resort case as it was with the ch/min-content floors, but
    # the one part of this that reliably behaves the same in every
    # browser context regardless of unit-resolution specifics.
    total_weight = sum(col_weights) or 1
    # this is what let one particular column balloon to ~270px on its own
    # in testing), `Nch` is bounded and predictable — it's "N characters
    # at this font's average width" using the SAME weight number
    # col_weights already computed (already clamped 4-16, i.e. already a
    # deliberately-bounded character-count estimate). The SUM of every
    col_template = " ".join(f"{w / total_weight * 100:.4f}%" for w in col_weights)
    row_min_height_pt = _ord_row_min_height_pt(rows) if align_rows else None
    return {"labels": label_objs, "rows": rows, "col_template": col_template, "col_weights": col_weights,
            "row_min_height_pt": row_min_height_pt, "merged": merged}

def _norm_spec_label(label):
    k = re.sub(r"\s+", "", (label or "").strip().lower())
    # "Luminare" was a typo (2026-12-19); both spellings share the old key.
    return "luminareefficacy" if k == "luminaireefficacy" else k

def _one_line_spec(value):
    """A specification's values one after the other on the same line; it only
    wraps at the end of the underline (Edy, 2026-12-25). A line break or extra
    spaces the user typed inside a value stay as typed; the form saves such a
    break as U+2028 (app.py's catSpecPack)."""
    out = ""
    for v in (value or "").split("\n"):
        if v.strip():
            v = v.replace("\u2028", "\n").rstrip()
            out += (" " if out[-1] in ",;/&+-–:" else ", ") + v if out else v
    return out

def _compact_multivalue_spec_line(value):
    """Collapse a '\\n'-joined multi-value spec (e.g. Luminare Efficacy's
    "100 lm/W\\n120 lm/W", one figure per Power tier) into one tidy printed
    line, same "3 or fewer -> comma list, more -> min-max range" rule the
    frontend's formatCatSpecPowerValue (app.py) already uses for Power's own
    multi-wattage display. Applied here, read-only, at render time only —
    the value handed in (and the saved draft it came from) keeps every
    value on its own line; see collectCatData()'s comment on why Efficacy
    can't afford Power's save-time compacting the way Power itself does."""
    vals = [v.strip() for v in (value or "").split("\n") if v.strip()]
    if not vals:
        return ""
    if len(vals) <= 3:
        return ", ".join(vals)
    nums, unit = [], None
    for v in vals:
        m = re.search(r"[\d.]+", v)
        nums.append(float(m.group()) if m else None)
    if any(n is None for n in nums):
        return ", ".join(vals)
    unit_match = re.search(r"[^\d.]+$", vals[0])
    unit = unit_match.group().strip() if unit_match else ""
    return f"{min(nums):g}-{max(nums):g}{unit}"

_WATT_SPACE_RE = re.compile(r"(\d)[\s\u00a0]+W(?![a-z])", re.I)


def tidy_watt(v):
    """No space before the W of a wattage (Edy, 2026-12-14): "2*9 W" and
    "9\u00a0W" both print as "2*9W" / "9W", same as the seeded presets."""
    return _WATT_SPACE_RE.sub(lambda m: m.group(1) + "W", str(v or ""))


_UNIT_SPACE_RE = re.compile(r"(\d)[ \t\u00a0]+(°|(?:K|mm|lm/W|lm|Hrs)(?![a-z]))", re.I)


# A temperature range, however it was joined: "-20°C to +50°C", "\u00b1-20°C ~ 50°C".
_TEMP_RANGE_RE = re.compile(
    r"^[ \t]*\u00b1?([+-]?\d+(?:\.\d+)?)[°˚º]C[ \t]*(?:to|~|–|—)[ \t]*([+-]?\d+(?:\.\d+)?)[°˚º]C[ \t]*$",
    re.I | re.M)


def _temp_range(m):
    """ "-20°C ~ +50°C" (Edy, 2026-12-23). Mirrors app.py's catAmbText."""
    return " ~ ".join(("+" if float(n) > 0 else "") + f"{float(n):g}°C" for n in m.groups())


def tidy_units(v):
    """No space before any unit the software adds (Edy, 2026-12-22): "12°",
    "2700K", "49*49mm", "500lm", "100lm/W", "50,000Hrs", "\u00b145°C".
    Mirrors app.py's catTidyUnits."""
    v = _UNIT_SPACE_RE.sub(r"\1\2", tidy_watt(v))
    v = re.sub(r"°[ \t\u00a0]+C(?![a-z])", "°C", v)
    v = re.sub(r"°C(?:[ \t\u00a0]*°C)+", "°C", v)   # typed "55°C", and the app added its own
    v = re.sub(r"^\u00b1?[ \t\u00a0]*(n/a)[ \t\u00a0]*°C$", "N/A", v, flags=re.I)   # typed "N/A", wrapped by the app
    v = _TEMP_RANGE_RE.sub(_temp_range, v)
    return re.sub(r"\u00b1[ \t\u00a0]+", "\u00b1", v)


_UNIT_KEYS = {"power", "wattage", "cct", "beamangle", "cutout", "lumen",
              "lifespan", "luminareefficacy", "ambienttemperature", "ambienttemp"}


def has_unit(label):
    """Columns and specs whose unit the software adds. "spec:..." is how pins
    and input history name a Technical Specification."""
    k = _norm_spec_label(re.sub(r"^spec:", "", str(label or "")))
    return k in _UNIT_KEYS or k.startswith("size")


def tidy_unit_list(label, values):
    """A dropdown's saved values, tidied, without the repeats that leaves."""
    if not has_unit(label) or not isinstance(values, list):
        return values
    return list(dict.fromkeys(tidy_units(v) for v in values))


def is_lamp_label(label):
    """Lamp / Lamp Holder / Lamp Base / Bulb: the word that replaces Power."""
    return re.match(r"(lamp|bulb)", _norm_spec_label(label)) is not None


def spec_lamp_values(specs):
    """(label, values) of a "Lamp" Technical Specification (Edy, 2026-12-21): a
    fitting that is only a frame holding a replaceable GU10/MR16 lamp has no
    wattage of its own, so its Power spec is switched to Lamp. None when the
    datasheet has no Lamp spec."""
    for s in specs or []:
        if is_lamp_label(s.get("label")):
            raw = s.get("value") if "value" in s else "\n".join(s.get("values") or [])
            vals = [v.strip() for v in re.split(r"[\n,]", str(raw or "")) if v.strip()]
            return (s.get("label") or "Lamp").strip(), vals
    return None


_NA_RE = re.compile(r"n\s*[/.]\s*a\.?|na", re.I)


def is_na(v):
    """N/A as a Technical Specification value (Edy, 2026-12-22)."""
    return _NA_RE.fullmatch(str(v or "").strip()) is not None


def spec_is_na(specs, match):
    """True when the spec whose normalized label passes `match` is N/A."""
    for s in specs or []:
        if match(_norm_spec_label(s.get("label"))):
            raw = s.get("value") if "value" in s else "\n".join(s.get("values") or [])
            vals = [v for v in str(raw or "").split("\n") if v.strip()]
            return bool(vals) and all(is_na(v) for v in vals)
    return False


def is_frame_only(data):
    """True when the datasheet prints the FRAME tab (Edy, 2026-12-23). The
    "Frame only" tick wins when the user set it; otherwise a light with a Lamp
    spec, or with Power marked N/A, is only a frame."""
    if isinstance(data.get("frame_only"), bool):
        return data["frame_only"]
    specs = data.get("specs")
    return spec_lamp_values(specs) is not None or spec_is_na(specs, lambda k: k == "power")


def spec_surface_only(specs):
    """True when every Mounting Type value is surface mounted: such a fitting
    has no cut-out, so the Ordering Table drops its Cut Out column."""
    for s in specs or []:
        if _norm_spec_label(s.get("label")) == "mountingtype":
            raw = s.get("value") if "value" in s else "\n".join(s.get("values") or [])
            vals = [v.strip() for v in re.split(r"[\n,/]", str(raw or "")) if v.strip()]
            return bool(vals) and all("surface" in v.lower() for v in vals)
    return False


def apply_spec_rules(ord_cols, specs):
    """Ordering Table columns as the Technical Specifications want them
    printed (Edy, 2026-12-21). With a Lamp spec the Power column becomes a
    shared "Lamp" column (one merged cell, like CCT) holding the lamp types,
    and the Lumen column goes (no lamp, no lumen figure). A surface-mounted
    fitting loses its Cut Out column. Power (or Lamp) marked N/A takes out
    that column and Lumen; Luminaire Efficacy N/A takes out Lumen (Edy,
    2026-12-22: a frame has neither). The editor applies the same rules, so
    this is a no-op for datasheets saved by it; it covers older sidecars."""
    lamp = spec_lamp_values(specs)
    lamp_label, lamp = lamp if lamp else ("Lamp", None)
    surface = spec_surface_only(specs)
    na_power = spec_is_na(specs, lambda k: k == "power" or is_lamp_label(k))
    na_lumen = na_power or spec_is_na(specs, lambda k: k == "luminareefficacy")
    if lamp is None and not surface and not na_lumen:
        return ord_cols
    out = []
    for c in ord_cols or []:
        key = _norm_spec_label(c.get("label"))
        if (lamp is not None or na_lumen) and key == "lumen":
            continue
        if na_power and (key == "power" or is_lamp_label(key)):
            continue
        if surface and key == "cutout":
            continue
        if lamp is not None and (key == "power" or is_lamp_label(key)):
            c = dict(c, label=lamp_label, values=lamp or [""])
        out.append(c)
    return out


def drop_empty_layout(ord_cols):
    """Ordering Table columns without an LED Layout column nobody filled in
    (Edy, 2026-12-22). "LED" can also be Eye, Head or Module, see
    CAT_LAYOUT_WORDS in app.py."""
    return [c for c in ord_cols or []
            if not re.fullmatch(r"(led|eye|head|module)s?layout", _norm_spec_label(c.get("label", "")))
            or any(str(v or "").strip() for v in c.get("values") or [])]


def is_model_no(label):
    return _norm_spec_label(label).rstrip(".") == "modelno"


def model_no_caps(v):
    """The Model No. code in capitals (Edy, 2026-12-24); line 2, the optional
    shape text, stays as typed. Mirrors app.py's catTidyFor."""
    code, nl, shape = str(v or "").partition("\n")
    return code.upper() + nl + shape


def _code_example_caps(code_example, ord_cols):
    """Ordering Code Example with its Model No. part in capitals."""
    for c in ord_cols or []:
        if is_model_no(c.get("label", "")):
            for v in c.get("values") or []:
                code = str(v or "").split("\n")[0].strip()
                if code and code != code.upper():
                    code_example = re.sub(r"(?<![^\s-])" + re.escape(code) + r"(?![^\s-])",
                                          lambda m: m.group(0).upper(), code_example)
    return code_example


# Special colors in the CCT column (Edy, 2026-12-25): anything with a word in
# it (Red, RGB, Tunable White). They print under the temperatures, without a
# K. Mirrors app.py's cctIsSpecial / cctTidy.
_CCT_WORD_K_RE = re.compile(r"^((?:.*[\s+/])?(?:red|green|blue|amber|yellow|orange|purple|violet|cyan|magenta|white|rgb\w*?|colou?r))\s*K$", re.I)


def cct_is_special(v):
    full = str(v or "").split("\n", 1)[-1]
    return re.search(r"[a-z]", re.sub(r"(\d)\s*K(?![a-z])", r"\1", full, flags=re.I), re.I) is not None


def tidy_cct(v):
    """ "RedK", saved while every typed value got a K, becomes "R" / "Red"."""
    m = _CCT_WORD_K_RE.match(str(v or "").split("\n", 1)[-1].strip())
    if not m:
        return tidy_units(v)
    full = m.group(1).strip()
    words = re.findall(r"[^\W_]+", full)
    code = "".join(str(round(int(re.sub(r"\D", "", w)) / 100)) if re.fullmatch(r"\d+K?", w, re.I)
                   else w if w == w.upper()
                   else (w[0] if len(words) > 1 or w.lower() in ("red", "green", "blue") else w[:2]).upper()
                   for w in words)
    return full if code == full else code + "\n" + full


def tidy_unit_columns(ord_cols):
    """Ordering Table columns with their units tidied and Model No. codes in
    capitals (row count unchanged)."""
    return [dict(c, values=[tidy_cct(v) for v in (c.get("values") or [])])
            if _norm_spec_label(c.get("label", "")) == "cct" else
            dict(c, values=[tidy_units(v) for v in (c.get("values") or [])])
            if has_unit(c.get("label", "")) else
            dict(c, values=[model_no_caps(v) for v in (c.get("values") or [])])
            if is_model_no(c.get("label", "")) else c
            for c in ord_cols or []]


def tidy_unit_specs(specs):
    """Technical Specifications with their units tidied."""
    return [dict(s, value=tidy_units(s.get("value", "")))
            if has_unit(s.get("label", "")) else s
            for s in specs or []]


# Common misspellings typed into datasheets, fixed wherever they appear
# (Edy, 2026-12-19: "Acsessories" was printed on many datasheets). Matches
# Acsessories / Acessories / Accesories / Accessory... and keeps the case
# the word was typed in.
_ACCESSORY_RE = re.compile(r"\bac[cs]*e+s+or(ies|y)\b", re.I)
_LUMINAIRE_RE = re.compile(r"\bluminare(s?)\b", re.I)   # "Luminare Efficacy" -> "Luminaire"


def _fix_case(found, right):
    if found.isupper():
        return right.upper()
    if found[:1].isupper():
        return right[:1].upper() + right[1:]
    return right


def fix_typos_text(v):
    if not isinstance(v, str) or not v or v.startswith("data:") or len(v) > 20000:
        return v
    v = _ACCESSORY_RE.sub(lambda m: _fix_case(m.group(0), "accessor" + m.group(1).lower()), v)
    return _LUMINAIRE_RE.sub(lambda m: _fix_case(m.group(0), "luminaire" + m.group(1).lower()), v)


def fix_typos(obj):
    """A copy of a datasheet's data with known misspellings corrected in every
    text field (photos and other data: URIs are left alone)."""
    if isinstance(obj, dict):
        return {k: fix_typos(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [fix_typos(v) for v in obj]
    return fix_typos_text(obj)


_WATT_UNIT_RE = re.compile(r"(\d)[\s\u00a0]*W(?![a-z/])", re.I)
_LUMEN_UNIT_RE = re.compile(r"(\d)[\s\u00a0]*lm(?![a-z/])", re.I)


def per_metre_power(data):
    """Strip lights and neon flex are sold by the metre: Power in W/m, Lumen in
    lm/m (Edy, 2026-12-25). Only for datasheets saved before the form had the
    unit (power_unit); after that the user's own choice counts. Mirrors
    app.py's catIsPerMetre."""
    if data.get("power_unit") or not (
            data.get("product_type") == "Striplight"
            or re.search(r"\b(strip|neon)", str(data.get("series") or data.get("project") or ""), re.I)):
        return data

    def conv(label, v):
        k = _norm_spec_label(label)
        if k in ("power", "wattage"):
            return _WATT_UNIT_RE.sub(r"\1W/m", str(v or ""))
        return _LUMEN_UNIT_RE.sub(r"\1lm/m", str(v or "")) if k == "lumen" else v

    return dict(
        data, power_unit="W/m",
        specs=[dict(s, value=conv(s.get("label"), s.get("value"))) for s in data.get("specs") or []],
        ordering_columns=[dict(c, values=[conv(c.get("label"), v) for v in c.get("values") or []])
                          for c in data.get("ordering_columns") or []])


def clean_datasheet(data):
    """A datasheet's form data as it should be saved and printed: known typos
    fixed, no space before units, strip lights and neon flex in W/m."""
    data = per_metre_power(fix_typos(data))
    if data.get("ordering_code_example"):
        data = dict(data, ordering_code_example=_code_example_caps(
            data["ordering_code_example"], data.get("ordering_columns")))
    for key, tidy in (("specs", tidy_unit_specs), ("ordering_columns", tidy_unit_columns)):
        if data.get(key):
            data = dict(data, **{key: tidy(data[key])})
    return data


_MULTI_POWER_RE = re.compile(r"^([\d.]+)\s*[x\u00d7*]\s*([\d.]+)\s*([a-z/]*)$", re.I)


def power_total_text(v):
    """ "2*9W" -> "18W" (Edy, 2026-12-14): a multi-source Power prints its
    real total in Technical Specifications. Mirrors app.py's catPowerTotalText."""
    s = str(v or "").strip()
    m = _MULTI_POWER_RE.match(s)
    if not m:
        return s
    total = round(float(m.group(1)) * float(m.group(2)), 2)
    return f"{total:g}{m.group(3) or 'W'}"


def spec_power_totals(specs, ord_cols):
    """Technical Specifications' Power/Wattage line, rebuilt from the
    Ordering Table's Power column when that column has multi-source values
    ("2*9W, 2*15W, 3*9W" -> "18W, 27W, 30W"). Same compact rule as the
    form's formatCatSpecPowerValue: 3 or fewer -> list, more -> min-max.
    Datasheets without a multi-source Power are left exactly as saved."""
    pcol = next((c for c in ord_cols or [] if _norm_spec_label(c.get("label", "")) == "power"), None)
    vals = [str(v or "").strip() for v in (pcol or {}).get("values") or []]
    vals = [v for v in vals if v]
    if not any(power_total_text(v) != v for v in vals):
        return specs
    totals = []
    for v in vals:
        t = power_total_text(v)
        if t not in totals:
            totals.append(t)
    num = lambda t: float((re.search(r"[\d.]+", t) or [0])[0] or 0)
    totals.sort(key=num)
    if len(totals) <= 3:
        line = ", ".join(totals)
    else:
        unit = (re.search(r"[^\d.]+$", totals[0]) or [""])[0].strip() or "W"
        line = f"{num(totals[0]):g}-{num(totals[-1]):g}{unit}"
    return [dict(s, value=line) if _norm_spec_label(s.get("label", "")) in ("power", "wattage") else s
            for s in specs or []]


def voltage_order_code(full):
    """Short Input Voltage ordering code (Edy, 2026-12-04), mirrors app.py's
    voltageOrderCode: mains keeps the first two digits of its top value
    ("220-240V" -> "24", "380-415V" -> "41"), a wide universal range adds U
    ("100-240V" -> "U24"), low-voltage DC adds DC ("24V DC" -> "24DC")."""
    s = str(full or "").strip()
    nums = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", s)]
    if not nums:
        return s
    top, low = max(nums), min(nums)
    fmt = lambda n: str(int(n)) if n == int(n) else str(n)
    if re.search(r"dc", s, re.I) or top < 100:
        return "-".join(fmt(n) for n in nums) + ("AC" if re.search(r"ac", s, re.I) else "DC")
    two = str(int(round(top)))[:2]
    return ("U" if len(nums) > 1 and low < 200 and top >= 200 else "") + two


def _shorten_voltage_codes(cols, code_example):
    """Datasheets saved before the short voltage code still carry the long
    one ("220-240") in the Input Voltage cells and the Ordering Code
    Example; rewrite both at render time so the bulk refresh updates them."""
    swaps = {}
    out = []
    for c in cols or []:
        if _norm_spec_label(c.get("label", "")) != "inputvoltage":
            out.append(c)
            continue
        vals = []
        for v in c.get("values") or []:
            v = v or ""
            first, _, full = v.partition("\n")
            full = (full or first).strip()
            new = voltage_order_code(full) if full else ""
            if new and first.strip() != new:
                swaps[first.strip()] = new
                v = new + "\n" + full if "\n" in v else v
            vals.append(v)
        out.append(dict(c, values=vals))
    if swaps and code_example:
        # one pass, longest first, so "220-240" -> "24" can't then be hit by
        # an old DC "24" -> "24DC" swap
        alt = "|".join(re.escape(k) for k in sorted(swaps, key=len, reverse=True))
        code_example = re.sub(r"(^|-)(" + alt + r")(?=-|$)",
                              lambda m: m.group(1) + swaps[m.group(2)], code_example)
    return out, code_example


def _company_html(data):
    """The client name for a template (autoescape is off): a bare "&" is
    escaped so a name like "X&REGAL" can't turn into a symbol."""
    return re.sub(r"&(?!(?:[a-z]+|#\d+);)", "&amp;", engine.clean_name(data.get("company")))

def render_datasheet_pdf(data, out_path, brand=None):
    """data keys: product_name, series, description, main_photo, lifestyle_photo,
    dimension_diagram (data-URI strings, any may be blank) each paired with
    <key>_zoom/_x/_y/_mask/_placeholder (see _photo_ctx), badges [{key,value}],
    specs [{label,value}], note, finish_colors [{hex,label}], ordering_code_example,
    ordering_columns [{label, values: [text, ...]}] — the form lets each column
    grow its own independent list of values (one column can have more entries
    than another, e.g. Model No. has 1 while Power has 5 wattage variants), but
    the table is rendered as genuine rows here: row i pulls column[c].values[i]
    for every column, left blank where a column has fewer values than the
    tallest one. A value's text may contain '\\n' for the two-line bold-code/
    plain-value style seen in the real sheets.

    <key>_placeholder (default True if absent, so a draft saved before this
    field existed keeps today's look) is a per-slot, user-owned checkbox —
    not an automatic preview-vs-generate switch — see _photo_ctx's own
    comment. Same value renders in the live preview and the real generated
    PDF alike, true WYSIWYG like every other photo-adjust control here."""
    # A datasheet is always Sololuce's, whichever profile is open: the live
    # preview used to pass the open profile, so on Artemis it printed the
    # Artemis logo (Generate already forced SOLOLUCE).
    brand = "SOLOLUCE"
    data = clean_datasheet(data)

    ord_cols, ord_code = _shorten_voltage_codes(
        apply_spec_rules(drop_empty_layout(data.get("ordering_columns")), data.get("specs")),
        data.get("ordering_code_example", ""))
    ordering_table = build_ordering_table(
        ord_cols,
        align_rows=bool(data.get("ordering_align_rows")),
        manual_widths=bool(data.get("ordering_manual_widths")))

    context = {
        "website": _strip_www(BRAND_WEBSITE.get(brand, "")),
        "product_name": data.get("product_name", ""),
        "series": data.get("series", ""),
        "frame_only": is_frame_only(data),
        "description": data.get("description", ""),
        "description_style_css": _description_style_css(data.get("description_style")),
        "badges": badge_layout(badges_for(data.get("badges"))),
        "specs": [{
            "label": s.get("label", ""),
            "value": _compact_multivalue_spec_line(s.get("value", "")).replace("\u2028", "\n")
                if _norm_spec_label(s.get("label", "")) == "luminareefficacy" or is_lamp_label(s.get("label"))
                else ("N/A" if is_na(s.get("value")) else _one_line_spec(s.get("value", ""))),
            "na": is_na(s.get("value")),
        } for s in spec_power_totals(data.get("specs") or [], ord_cols)],
        "note": _bold_by_request(data.get("note", "")),
        "finish_colors": [dict({"hex": c.get("hex", "#ffffff"), "label": c.get("label", "")},
                               **_finish_label_layout(c.get("label", "")))
                          for c in (data.get("finish_colors") or [])],
        "ordering_code_example": ord_code,
        "ordering_table": ordering_table,
        # The 3 free zones of the 2x2 "Dimension Diagram" grid (bottom-right
        # stays fixed as the diagram itself, via _photo_ctx below) — each a
        # generic photo with its own user-typed label (Optional Accessories,
        # a second angle, whatever that product's sheet needs there).
        "extra_photo_1_label": data.get("extra_photo_1_label", ""),
        "extra_photo_2_label": data.get("extra_photo_2_label", ""),
        "extra_photo_3_label": data.get("extra_photo_3_label", ""),
        # Dimension Diagram's own optional caption — same "printed only if
        # typed, no reserved space otherwise" contract as the 3 extra zones
        # above, see photo_cell_captioned's own comment in the template.
        "dimension_diagram_label": data.get("dimension_diagram_label", ""),
    }
    context.update(_photo_ctx(data, "main_photo"))
    context.update(_photo_ctx(data, "lifestyle_photo"))
    context.update(_photo_ctx(data, "dimension_diagram"))
    context.update(_photo_ctx(data, "extra_photo_1"))
    context.update(_photo_ctx(data, "extra_photo_2"))
    context.update(_photo_ctx(data, "extra_photo_3"))
    # Mask anchor — WHERE the mask box itself sits within its frame when
    # Mask Size is under 100% (independent of mask_x/mask_y's own job,
    # which is how the PHOTO pans *inside* the mask — two different boxes,
    # two different positions). 0/50/100 on each axis, same convention
    # photo pan already uses, converted to flex-start/center/flex-end in
    # the template (see photo_cell_captioned's own comment). Default
    # 100/100 (bottom-right) matches the fixed hardcoded position these 4
    # zones always used before this was configurable, so an existing
    # saved product with no anchor fields yet renders identically to
    # before. Scoped to just these 4 — same "Dimension Diagram + the 3
    # Extra Photo zones" set the Align buttons themselves are scoped to —
    # Main/Application Photo keep their own fixed anchor, not configurable.
    for _key in ("dimension_diagram", "extra_photo_1", "extra_photo_2", "extra_photo_3"):
        context[f"{_key}_mask_anchor_x"] = data.get(f"{_key}_mask_anchor_x", 100)
        context[f"{_key}_mask_anchor_y"] = data.get(f"{_key}_mask_anchor_y", 100)
    # The top row of the 2x2 grid (Extra Zone 1 top-left, Extra Zone 2
    # top-right) is only worth its own vertical space when there's
    # something there — a photo, or the user explicitly checked "Show
    # this zone" to reserve the space ahead of adding one later. With
    # neither, per explicit request, the whole top row is omitted rather
    # than rendering two empty dashed placeholders, and the space goes
    # back to the Ordering Table below (the Application Photo and the
    # Extra Zone 3 + Dimension Diagram row both already anchor to the
    # bottom of their column, so they simply move up to fill the gap).
    context["extra_top_row_active"] = bool(
        context["extra_photo_1"] or data.get("extra_photo_1_show")
        or context["extra_photo_2"] or data.get("extra_photo_2_show")
    )
    # Merge lives on Top Left (extra_photo_1) specifically — checking it
    # combines Top Left + Top Right into one full-width zone using Top
    # Left's own photo/zoom/pan/mask, for a panoramic shot too wide/short
    # for either square-ish zone alone. Top Right's own upload (if any)
    # just goes unused while merged, never touched, so unmerging brings it
    # right back.
    context["extra_top_merged"] = bool(data.get("extra_photo_1_merged"))
    # Optional, only meaningful once merged — lets the merged zone's own
    # box height follow its real photo's aspect ratio instead of always
    # claiming its default flex share, freeing up leftover space for
    # Bottom Left/Bottom Right below (see the template's own
    # autoSizeTopRowToPicture comment for the full mechanics). Off by
    # default — an old saved draft with no such field yet renders exactly
    # as it always has.
    context["extra_top_autosize"] = bool(data.get("extra_photo_1_autosize"))
    # Manual override, on top of the automatic aspect-ratio math — explicit
    # request: auto-size can only ever hug the uploaded PICTURE FILE's own
    # outer pixel dimensions, it has no way to know whether that file has
    # real content baked right up to its edges or a wide white margin
    # around it, so there's no way to make the automatic value "smarter"
    # about that. This just hands over a direct number the user can type
    # (in app.py's own popover) that wins outright over the computed one —
    # see the template's own autoSizeTopRowToPicture comment for the
    # clamping/fallback details. 0/absent keeps pure automatic behavior.
    try:
        context["extra_top_autosize_h"] = int(data.get("extra_photo_1_autosize_h") or 0)
    except (TypeError, ValueError):
        context["extra_top_autosize_h"] = 0
    # Photo rows split (Edy, 2026-11-20): 0 = standard layout (top row
    # grows first, capped at 220px), the editor's checkbox off. 15-50 = the
    # top row (Top Left/Right)
    # gets that % of the photo area's height and the bottom row
    # (Bottom Left/Right) the rest, so short accessory strips on top leave
    # room for a bigger picture below. Wins over the merged top row's
    # auto-size when set.
    try:
        split = int(float(data.get("photo_rows_split") or 0))
    except (TypeError, ValueError):
        split = 0
    context["photo_rows_split"] = max(15, min(50, split)) if split else 0
    # Same merge, same reasoning, one row down — Bottom Left (extra_photo_3)
    # + Dimension Diagram this time. Unlike the top row, this bottom row is
    # never skipped/collapsed regardless of merge state (Bottom Left +
    # Dimension Diagram always show), so merging here only ever changes
    # what's INSIDE the row, never whether it renders at all.
    context["extra_bottom_merged"] = bool(data.get("extra_photo_3_merged"))
    # A merged zone prints the LEFT photo only. If the left zone is empty but
    # the right one (Top Right / Bottom Right) has a photo, print that one
    # wide instead of an empty box. The editor moves it over on tick; this
    # covers datasheets saved before that.
    for _merged, _left, _right in (("extra_top_merged", "extra_photo_1", "extra_photo_2"),
                                   ("extra_bottom_merged", "extra_photo_3", "dimension_diagram")):
        if context[_merged] and not context[_left] and context[_right]:
            for _suf in ("", "_zoom", "_x", "_y", "_mask", "_mask_anchor_x", "_mask_anchor_y"):
                context[_left + _suf] = context[_right + _suf]
            if not context.get(_left + "_label") and context.get(_right + "_label"):
                context[_left + "_label"] = context[_right + "_label"]
    if context["extra_top_merged"] and context["extra_photo_1"]:
        context["extra_top_row_active"] = True
    # Vertical merges (Edy, 2026-12-04): Top Left + Bottom Left
    # (extra_photo_1_vmerged) and Top Right + Bottom Right
    # (extra_photo_2_vmerged) join into one tall zone that prints the TOP
    # photo. They share zones with the side-by-side merges above, so they
    # only apply while neither of those is on (the editor never saves both).
    # photo_vcols: [left column, right column] for the template; empty =
    # the usual two-row layout.
    context["photo_vcols"] = []
    vleft = bool(data.get("extra_photo_1_vmerged"))
    vright = bool(data.get("extra_photo_2_vmerged"))
    if (vleft or vright) and not (context["extra_top_merged"] or context["extra_bottom_merged"]):
        def _cell(key, label_key=None):
            return {"src": context[key], "mask": context[key + "_mask"],
                    "x": context[key + "_x"], "y": context[key + "_y"],
                    "zoom": context[key + "_zoom"],
                    "placeholder": context[key + "_placeholder"],
                    "label": context.get((label_key or key) + "_label", ""),
                    "ax": context[key + "_mask_anchor_x"],
                    "ay": context[key + "_mask_anchor_y"]}
        for on, top, bottom in ((vleft, "extra_photo_1", "extra_photo_3"),
                                (vright, "extra_photo_2", "dimension_diagram")):
            # Same fallback as the side-by-side merge: an empty top zone
            # prints the bottom one's photo instead of an empty box.
            if on and not context[top] and context[bottom]:
                for _suf in ("", "_zoom", "_x", "_y", "_mask", "_mask_anchor_x", "_mask_anchor_y"):
                    context[top + _suf] = context[bottom + _suf]
                if not context.get(top + "_label") and context.get(bottom + "_label"):
                    context[top + "_label"] = context[bottom + "_label"]
            context["photo_vcols"].append({"merged": on, "top": _cell(top), "bottom": _cell(bottom)})
    context["strip_table"] = data.get("strip_table") or ""   # Strip Lights layout: the table runs over the pages
    context.setdefault("logo_src", _brand_logo_data_uri(brand))
    out = render_pdf("sololuce_datasheet.html", context, out_path)
    if data.get("fit_one_page"):
        out = _fit_datasheet_to_one_page(context, out_path)
    return out

# "Fit to one page" (per-datasheet checkbox, off by default): when a datasheet
# would spill onto a second page, shrink ONLY the body (the two-column section
# and the Ordering Table block — header/footer stay exactly as they are) with
# CSS zoom, using the largest zoom that still prints as one page. Pagination is
# Chromium's print-only decision, so there's no reliable way to predict it from
# the DOM — this just re-renders and counts the real PDF's pages. A datasheet
# that already fits is never touched (zero extra renders), and one that can't
# fit even at FIT_MIN_ZOOM is left as its normal multi-page output rather than
# printing unreadably small text.
FIT_MIN_ZOOM = 0.70

def _pdf_page_count(path):
    import fitz
    with fitz.open(path) as doc:
        return doc.page_count

# Last zoom (in %) that fit, reused as the first guess on the next call.
# Consecutive previews of the same datasheet almost always land on the same
# or a neighbouring zoom, so starting there usually settles in 2-3 renders
# instead of the ~7 a cold 70..100 binary search costs. Only a starting
# guess: the result is the same largest-fitting zoom either way.
_fit_hint = {"z": None}

def _fit_datasheet_to_one_page(context, out_path):
    if _pdf_page_count(out_path) <= 1:
        return out_path
    state = {"last": None}
    def fits(zp):
        state["last"] = zp
        render_pdf("sololuce_datasheet.html", dict(context, fit_zoom=zp / 100), out_path)
        return _pdf_page_count(out_path) <= 1
    zmin = int(round(FIT_MIN_ZOOM * 100))
    lo, hi = None, 100  # lo: largest zoom known to fit; hi: smallest known not to
    hint = _fit_hint["z"]
    if hint is not None and zmin <= hint < 100:
        if fits(hint):
            lo = hint
            if hint + 1 < hi:
                if fits(hint + 1):
                    lo = hint + 1
                else:
                    hi = hint + 1
        else:
            hi = hint
    if lo is None:
        if hi <= zmin or not fits(zmin):
            return render_pdf("sololuce_datasheet.html", context, out_path)
        lo = zmin
    # Binary search for the largest zoom (to 0.01) that still fits.
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if fits(mid):
            lo = mid
        else:
            hi = mid
    # The last probe may have been a miss; re-render the best fit if so.
    if state["last"] != lo:
        fits(lo)
    _fit_hint["z"] = lo
    return out_path

# ----------------------------------------------------------------------------
# Full Catalog Builder (see catalog_builder.py) — Index and Pre-index, the
# only pages in the assembled book this app still generates itself. Front/
# back matter (cover, introduction, ending) and every family's own divider
# page are files the user uploads and catalog_builder.py inserts verbatim —
# this app only decides where they go and how the surrounding pages are
# numbered/tabbed, it doesn't invent their content. Sololuce-only, like the
# datasheet itself, so there's no brand parameter here — always SOLOLUCE's
# logo/website. These are called directly by catalog_builder.py, never
# through RENDERERS (that dict is doc_type-keyed for /api/generate's
# one-document-at-a-time flow; these are internal pieces of one
# multi-document assembly, not a doc_type of their own). Index and
# Pre-index are deliberately dumb/stateless — catalog_builder.py calls each
# one twice (placeholder numbers to measure page count, then real numbers
# once every page's final position is known) rather than either render
# function knowing anything about "placeholder vs final" itself.
# ----------------------------------------------------------------------------

def render_catalog_index_pdf(sections, out_path):
    """sections: [{label, start_page}] — already filtered to non-empty
    sections by catalog_builder.py before this is called."""
    context = {
        "website": BRAND_WEBSITE.get("SOLOLUCE", ""),
        "sections": sections,
    }
    context.setdefault("logo_src", _brand_logo_data_uri("SOLOLUCE"))
    return render_pdf("catalog_index.html", context, out_path)

def render_catalog_index_grid_pdf(section_label, categories, out_path):
    """The photo-grid Index for one whole SECTION — every one of its
    categories rendered as a stacked block (label+color-bar, then its own
    product grid) in ONE continuous flow, so short categories can share a
    physical page rather than each one always starting fresh (page
    insertion is page-granular — see catalog_builder.py's build_full_catalog
    Phase C/E/F — so "categories share a page" is only achievable by
    rendering them together like this, not as separate per-category PDFs).
    categories: [{number, label, tab_color, rows}], each rows:
    [{product_name, page_number, main_photo, main_photo_zoom, main_photo_x,
    main_photo_y, main_photo_mask}] — already in Index display order (and
    already excluded-filtered) by catalog_builder.py's compute_index_rows.
    number is 1-indexed within this section (resets per section), rendered
    zero-padded as "01", "02"..."""
    context = {
        "website": BRAND_WEBSITE.get("SOLOLUCE", ""),
        "section_label": section_label,
        "categories": categories,
    }
    context.setdefault("logo_src", _brand_logo_data_uri("SOLOLUCE"))
    return render_pdf("catalog_preindex.html", context, out_path)

# ----------------------------------------------------------------------------
# Expense Report (EXP) — unlike CAT, this is a normal multi-brand doc type
# (see engine.FOLDER_KEYS: no Sololuce-style brand lock), but the user
# explicitly asked for each brand to get its own genuinely distinct visual
# design rather than one shared layout with a swapped logo — so each brand
# gets its own template file instead of one template branching on `brand`.
# Falls back to Artemis's template for any future brand not in this map yet,
# same convention as engine.template_path()'s own brand fallback.
# ----------------------------------------------------------------------------
EXPENSE_TEMPLATES = {
    "ARTEMIS": "expense_artemis.html",
    "SOLOLUCE": "expense_sololuce.html",
    "ADS": "expense_ads.html",
    "WATT": "expense_watt.html",
}

def render_expense_pdf(data, out_path, brand=None):
    """data keys: company(employee name), category, number, date, period_from,
    period_to, currency, rows[{date,product,description,payment_method,amount}].
    Reuses the "company"/"project" filename slots the same way collectCatData()
    reuses "company" for product_name — see collectExpData() in app.py."""
    brand = (brand or "ARTEMIS").upper()
    currency = (data.get("currency") or "AED").strip() or "AED"

    raw_rows = data.get("rows") or []
    rows = []
    total = 0.0
    for i, r in enumerate(raw_rows):
        amount = _f(r.get("amount"))
        total += amount
        rows.append({
            "no": i + 1,
            "date": _fmt_date(r.get("date", "")),
            "product": r.get("product", ""),
            "description": r.get("description", ""),
            "payment_method": r.get("payment_method", ""),
            "amount": f"{currency} {money(amount)}",
        })

    context = {
        "brand_label": engine.BRANDS.get(brand, brand),
        "website": BRAND_WEBSITE.get(brand, ""),
        "employee": _company_html(data),
        "category": data.get("category", ""),
        "report_number": data.get("number", ""),
        "date": _fmt_date(data.get("date", "")),
        "period_from": _fmt_date(data.get("period_from", "")),
        "period_to": _fmt_date(data.get("period_to", "")),
        "rows": rows,
        "total": f"{currency} {money(total)}",
        # Reuses the same converter Quotation's own "Amount in Words" already
        # uses; the subunit (Fils/Cents/Pence...) comes from CURRENCY_SUBUNITS.
        "amount_words": number_to_words(total, currency=currency),
    }
    if brand == "ADS":
        context["theme"] = ads_theme(data.get("_ads_shade"))
    context.setdefault("logo_src", _brand_logo_data_uri(brand))
    template_name = EXPENSE_TEMPLATES.get(brand, EXPENSE_TEMPLATES["ARTEMIS"])
    return render_pdf(template_name, context, out_path)

def _il_plain(html_text):
    """Rich-text description -> plain lines (for the Excel copy)."""
    t = re.sub(r"<br\s*/?>|</(div|p)>", "\n", str(html_text or ""), flags=re.I)
    t = _html.unescape(re.sub(r"<[^>]+>", "", t)).replace("\xa0", " ")
    return "\n".join(ln.strip() for ln in t.split("\n") if ln.strip())

ITEM_LIST_LABEL_FIELDS = [("Name", "il_name"), ("Code", "il_code"), ("Power", "il_power"), ("CCT", "il_cct"),
                          ("Size", "il_size"), ("IP Rating", "il_ip"), ("Control", "il_control"),
                          ("Beam Angle", "il_beam")]

def item_list_rows(data):
    """Rows for the Item List (PDF and Excel). The il_* fields are filled on
    the form from each description (app.py's ilParse) and are plain text."""
    rows = []
    for i, it in enumerate(data.get("items", []) or []):
        g = lambda k: str(it.get(k) or "").strip()
        rows.append({
            "no": str(i + 1),
            "brand": g("il_brand") or "SOLOLUCE",
            "photo": it.get("photo") or "",
            "name": g("il_name"),
            "desc": it.get("description", ""),
            "desc_text": _il_plain(it.get("description", "")),
            "power": g("il_power"), "cct": g("il_cct"), "size": g("il_size"), "beam": g("il_beam"),
            "finish": g("il_finish"), "control": g("il_control"),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(it.get("qty")) if str(it.get("qty") or "").strip() else "",
            "label": [(k, g(f)) for k, f in ITEM_LIST_LABEL_FIELDS if g(f)],
        })
    return rows

def item_list_meta(data):
    meta = [("Date", _fmt_date(data.get("date", "")))]
    if str(data.get("rev", "")).strip() not in ("",):
        meta.append(("Rev", str(data.get("rev")).strip()))
    sup = _il_plain(_company_html(data))
    if sup:
        meta.insert(0, ("To", sup.replace("\n", " ")))
    proj = _il_plain(data.get("project", ""))
    if proj:
        meta.insert(1 if sup else 0, ("Project", proj.replace("\n", " ")))
    return meta

SOLOLUCE_WORDMARK = os.path.join(DOC_HTML_STATIC, "sololuce-wordmark.png")

def render_item_list_pdf(data, out_path, brand=None):
    """Purchase Order in "Item List" mode (data.po_mode == "item_list"):
    no prices, product columns and a Sololuce box label per line."""
    rows = item_list_rows(data)
    esc = lambda v: _html.escape(str(v or ""))
    for i, r in enumerate(rows):
        for k in ("brand", "name", "power", "cct", "size", "beam", "finish", "control", "unit"):
            r[k] = esc(r[k])
        r["label"] = [(esc(k), esc(v)) for k, v in r["label"]]
        r["photoUrl"] = r["photo"]
        r["rowStyle"] = "background:#f8fafb;" if i % 2 else "background:#ffffff;"
    with open(SOLOLUCE_WORDMARK, "rb") as f:
        sololuce_src = "data:image/png;base64," + base64.b64encode(f.read()).decode("ascii")
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "number": esc(data.get("number", "")),
        "rev": esc(data.get("rev", "")),
        "meta": [(esc(k), esc(v)) for k, v in item_list_meta(data)],
        "items": rows,
        "sololuce_src": sololuce_src,
    }
    return render_pdf("item_list.html", context, out_path)

def write_item_list_xlsx(data, xlsx_path, brand=None):
    return engine.build_item_list_workbook(item_list_rows(data), item_list_meta(data), xlsx_path,
                                           logo_path=doc_logo_path(brand),
                                           label_logo_path=SOLOLUCE_WORDMARK)

def render_purchase_order_pdf(data, out_path, brand=None):
    if (data.get("po_mode") or "") in ("list", "item_list"):
        return render_item_list_pdf(data, out_path, brand=brand)
    return _render_purchase_order_pdf(data, out_path, brand=brand)

def _render_purchase_order_pdf(data, out_path, brand=None):
    """New doc type "PO" (Purchase Order to a supplier), ported from the
    design handoff's Purchase Order.dc.html. Built and edited from the Build
    tab exactly like a Quotation (QTN2): same supplier block fields (the
    Client/Company card relabelled "Supplier"), same line items, same
    Discount & VAT card, a status pill (Draft / Pending Approval / Approved
    / Sent / Received / None) and Terms & Instructions (delivery / payment /
    note). No Type/Photo columns: the design has none.
    data keys: number, date, required_by, project, company(supplier name),
    customer_attn, customer_address, status, items[{description,unit,qty,
    price}], discount, vat, po_terms{delivery,payment,note}"""
    cur = doc_currency(data)
    items_in = data.get("items", []) or []
    totals = compute_totals(items_in, data.get("discount"), data.get("vat"))
    vat_pct = totals["vat_pct"]

    rows = []
    for i, it in enumerate(items_in):
        qty = _f(it.get("qty"))
        price = _f(it.get("price"))
        amount = qty * price
        row_vat = amount * vat_pct / 100 if (totals["vat_enabled"] and vat_pct is not None) else None
        rows.append({
            "no": str(i + 1).zfill(2),
            "desc": it.get("description", ""),
            "unit": it.get("unit", "PCS"),
            "qty": num_display(qty),
            "price": money(price),
            "vat": money(row_vat) if row_vat is not None else "",
            "amount": money(amount),
            "rowStyle": "background:#f8fafb;" if i % 2 else "background:#ffffff;",
        })

    status = (data.get("status") or "Draft").strip()
    terms = data.get("po_terms") or {}
    context = {
        "company": company_info(brand),
        **brand_doc_style(brand, data.get("_ads_shade")),
        "supplier": {
            "name": _company_html(data),
            "attn": data.get("customer_attn", ""),
            "address": data.get("customer_address", ""),
        },
        "po_number": data.get("number", ""),
        "date": _fmt_date(data.get("date", "")),
        "required_by": _fmt_date(data.get("required_by", "")) if data.get("required_by") else "",
        "project": data.get("project", ""),
        "show_status": status.lower() != "none",
        "status": status,
        "items": rows,
        "vat_col_visible": totals["vat_enabled"] and vat_pct is not None,
        "vat_col_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "subtotal": money(totals["subtotal"]),
        "discount_visible": totals["discount_enabled"],
        "discount_amount": money(totals["discount_amount"]),
        "price_after_discount": money(totals["price_after_discount"]),
        "vat_visible": totals["vat_enabled"],
        "vat_label": f"VAT {vat_pct:g}%" if vat_pct is not None else "VAT",
        "vat_amount": money(totals["vat_amount"]),
        "total": f"{cur} {money(totals['total'])}",
        "amount_words": number_to_words(totals["total"], currency=cur),
        "currency": cur,
        # Plain-text inputs in the form, and this Jinja env has autoescape
        # off (rich-text fields carry real HTML), so escape these here.
        "terms": {k: _html.escape(str(terms.get(k) if k in terms else PO_TERMS_DEFAULT[k]))
                  for k in ("delivery", "payment", "note")},
    }
    return render_pdf("purchase_order.html", context, out_path)

PO_TERMS_DEFAULT = {
    "delivery": "To site as per address above, on or before required date.",
    "payment": "30 days from receipt of a valid tax invoice.",
    "note": "Supply strictly as per specification; substitutes require prior approval.",
}

def render_statement_pdf(data, out_path, brand=None):
    """Client Statement of Account (Edy, 2026-12-18, option C): account
    summary, every transaction in the period with a running balance, the
    invoices still to pay and an ageing line. mode "unpaid" leaves out the
    transaction table and groups the unpaid invoices by project.
    data = app._soa_build(...) plus customer_name, customer_lines[], project,
    terms. Plain text everywhere: escaped here (autoescape is off)."""
    from html import escape as _e
    cur = data.get("currency") or "AED"
    style = brand_doc_style(brand)
    mode = "unpaid" if data.get("mode") == "unpaid" else "all"
    start, end = data.get("start") or "", data.get("end") or ""
    projects = data.get("projects") or []
    show_proj = not data.get("project") and len(projects) > 1
    m = lambda v: money(v or 0)
    lines = []
    if start:
        lines.append({"date": _fmt_date(start), "text": "Opening balance", "project": "", "due": "",
                      "debit": "", "credit": "", "balance": m(data.get("opening")), "cls": "open"})
    for t in data.get("lines") or []:
        lines.append({"date": _fmt_date(t.get("date") or ""), "text": _e(t.get("text") or ""),
                      "project": _e(t.get("project") or ""), "due": _fmt_date(t.get("due") or ""),
                      "debit": m(t["debit"]) if t.get("debit") else "", "credit": m(t["credit"]) if t.get("credit") else "",
                      "balance": m(t.get("balance")), "cls": t.get("kind") or ""})
    unpaid, groups = [], {}
    for e in data.get("unpaid") or []:
        late = e.get("late")
        if late is not None and late > 0:
            due_txt, late_cls = f"{late} day{'s' if late != 1 else ''} late", "late"
        elif late == 0:
            due_txt, late_cls = "Due today", "soon"
        elif late is not None:
            due_txt, late_cls = f"in {-late} day{'s' if late != -1 else ''}", "soon" if -late <= 7 else ""
        else:
            due_txt, late_cls = "", ""
        row = {"inv": _e(str(e.get("inv") or "")), "project": _e(e.get("project") or ""),
               "date": _fmt_date(e.get("date") or ""), "due": _fmt_date(e.get("due") or "") or "—",
               "due_txt": due_txt, "late_cls": late_cls, "amount": m(e.get("amount")),
               "paid": m(e.get("paid")), "balance": m(e.get("balance"))}
        unpaid.append(row)
        g = groups.setdefault(e.get("project") or "", {"name": _e(e.get("project") or "No project"), "rows": [],
                                                       "amount": 0.0, "paid": 0.0, "balance": 0.0})
        g["rows"].append(row)
        g["amount"] += e.get("amount") or 0
        g["paid"] += e.get("paid") or 0
        g["balance"] += e.get("balance") or 0
    group_list = [{**g, "amount": m(g["amount"]), "paid": m(g["paid"]), "balance": m(g["balance"])}
                  for _k, g in sorted(groups.items(), key=lambda kv: kv[0].lower())]
    ag = data.get("ageing") or [0, 0, 0, 0, 0]
    ageing = [{"label": l, "value": m(v), "cls": c if v > 0.005 else "zero"} for l, v, c in
              zip(["Not yet due", "1–30 days late", "31–60 days late", "61–90 days late", "Over 90 days"], ag,
                  ["ok", "late", "late", "late", "late"])]
    if mode == "unpaid":
        balance = max(0.0, data.get("balance_due") or 0)
    else:
        balance = max(0.0, data.get("closing") or 0)
    overdue = data.get("overdue") or 0
    context = {
        "company": company_info(brand), **style, "bank": bank_info(brand),
        "customer_name": _e(data.get("customer_name") or ""),
        "customer_lines": [_e(x) for x in (data.get("customer_lines") or []) if str(x).strip()],
        "project": _e(data.get("project") or ("All (%d)" % len(projects) if len(projects) > 1 else (projects[0] if projects else "—"))),
        "date": _fmt_date(end or datetime.date.today().isoformat()),
        "period": (f"{_fmt_date(start)} – {_fmt_date(end)}" if start else f"Up to {_fmt_date(end)}"),
        "terms": _e(data.get("terms") or ""), "currency": _e(cur), "mode": mode, "show_proj": show_proj,
        "opening": m(data.get("opening")), "has_opening": bool(start),
        "invoiced": m(data.get("invoiced")), "paid": m(data.get("paid")), "credited": m(data.get("credited")),
        "has_credit": (data.get("credited") or 0) > 0.005,
        "overdue": m(overdue), "overdue_any": overdue > 0.005,
        "lines": lines, "unpaid": unpaid, "groups": group_list, "group_by_project": show_proj,
        "ageing": ageing, "balance_plain": m(balance), "balance": f"{cur} {m(balance)}",
        "balance_sub": (f"of which {cur} {m(overdue)} is overdue" if overdue > 0.005 else number_to_words(balance, currency=cur)),
        "mixed": bool(data.get("mixed")),
    }
    return render_pdf("statement.html", context, out_path)

RENDERERS = {"QTN2": render_quotation_pdf, "CAT": render_datasheet_pdf, "EXP": render_expense_pdf,
             "INV": render_invoice_pdf, "DO": render_delivery_order_pdf, "PI": render_proforma_invoice_pdf,
             "RV": render_payment_receipt_pdf, "CN": render_credit_note_pdf,
             "PO": render_purchase_order_pdf}
