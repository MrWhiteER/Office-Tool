"""Closest past price for a line item, per client.

Edy (2026-12-04): while entering a line item for a client (e.g. LTS), show
the price we last gave THAT client for the same item. Lights have so many
details that an exact match rarely exists, so past items are ranked by how
close they are (product/code, wattage, CCT, beam, size, dimming, finish,
IP) and the nearest ones are shown with their price, date and document
number, plus which details differ.

Matching reads the description TEXT (the composed first line + CODE: line,
and whatever legacy descriptions say), not the builder's structured state,
so it works for every document type and for years of hand-typed history.

Pure functions here; app.py owns folders, brand and the HTTP route.
"""
import html
import os
import re
import threading

_TAG_RE = re.compile(r"<[^>]+>")
_BR_RE = re.compile(r"<br\s*/?>|</div>|</p>", re.I)


def plain_text(desc):
    if not desc:
        return ""
    s = _BR_RE.sub("\n", str(desc))
    s = _TAG_RE.sub("", s)
    return html.unescape(s).replace("\xa0", " ").strip()


# ---------------------------------------------------------------- features
_CODE_RE = re.compile(r"\bCODE\s*[:.]?\s*([A-Z0-9][A-Z0-9\-./+]*)", re.I)
_WATT_RE = re.compile(r"(?<![\w.])(\d{1,4}(?:\.\d+)?)\s*W(?:ATTS?)?(?![A-Z0-9])", re.I)
_WATT_PER_M_RE = re.compile(r"(?<![\w.])(\d{1,3}(?:\.\d+)?)\s*W\s*/\s*M(?:TR)?\b", re.I)
_CCT_RE = re.compile(r"(?<!\d)(\d{4})\s*K\b", re.I)
_BEAM_RE = re.compile(r"(?<![\w.])(\d{1,3})\s*(?:°|º|DEG(?:REES?)?\b)", re.I)
_IP_RE = re.compile(r"\bIP\s?(\d{2})\b", re.I)
_SIZE_RE = re.compile(r"(?<![\w.])(\d{2,4}(?:\.\d+)?)\s*[X×*]\s*(\d{2,4}(?:\.\d+)?)(?:\s*[X×*]\s*(\d{2,4}(?:\.\d+)?))?", re.I)
_DIA_RE = re.compile(r"(?:Ø|DIA(?:METER)?\.?\s*:?)\s*(\d{2,4})", re.I)
_DIMMING = [
    ("DALI", re.compile(r"\bDALI\b", re.I)),
    ("0-10V", re.compile(r"\b[01]\s*-\s*10\s*V\b", re.I)),
    ("TRIAC", re.compile(r"\bTRIAC\b|\bPHASE\s*CUT\b|\bLEADING\s*EDGE\b|\bTRAILING\s*EDGE\b", re.I)),
    ("DMX", re.compile(r"\bDMX\b", re.I)),
    ("CASAMBI", re.compile(r"\bCASAMBI\b", re.I)),
    ("ZIGBEE", re.compile(r"\bZIGBEE\b", re.I)),
    ("NON-DIMMABLE", re.compile(r"\bNON[\s-]*DIMM(?:ABLE)?\b|\bON\s*/\s*OFF\b", re.I)),
]
_COLOR_WORDS = ["WHITE", "BLACK", "GREY", "GRAY", "SILVER", "GOLD", "CHAMPAGNE", "BRONZE",
                "NICKEL", "CORTEN", "ANTHRACITE", "CHROME", "COPPER", "BRASS", "TITANIUM"]
_COLOR_RE = re.compile(r"\b(" + "|".join(_COLOR_WORDS) + r")\b", re.I)
_LIGHT_COLOR_RE = re.compile(r"\b(RGBW|RGB|TUNABLE\s*WHITE|DIM\s*TO\s*WARM)\b", re.I)

# Words that say nothing about WHICH product it is.
_STOP = {
    "LED", "LIGHT", "LIGHTS", "LIGHTING", "WITH", "AND", "THE", "FOR", "FROM", "INCLUDING",
    "INCL", "COLOR", "COLOUR", "FINISH", "BODY", "DRIVER", "WATT", "WATTS", "BEAM", "ANGLE",
    "TYPE", "MODEL", "CODE", "SIZE", "CUT", "OUT", "CUTOUT", "SUPPLY", "INSTALLATION",
    "PCS", "NOS", "SET", "UNIT", "TEMPERATURE", "DIMMABLE", "DIMMING", "CONTROL",
    "CONTROLS", "RATING", "OPTION", "OPTIONS", "MM", "CM", "MTR", "BRAND", "VOLTAGE",
    "DALI", "DMX", "TRIAC", "CASAMBI", "ZIGBEE", "NON-DIMMABLE", "NON", "PHASE",
    "RGB", "RGBW", "TUNABLE",
} | set(_COLOR_WORDS)
_WORD_RE = re.compile(r"[A-Z][A-Z0-9\-]{2,}", re.I)


def _num(s):
    try:
        f = float(s)
        return str(int(f)) if f == int(f) else str(f)
    except (TypeError, ValueError):
        return str(s)


def features(desc):
    """Pull the comparable details out of one item description."""
    text = plain_text(desc)
    # "BRAND: SOLOLUCE" is on every built item, so it says nothing about
    # which product this is (Edy's 2026-12-04 description format).
    text = "\n".join(l for l in text.split("\n") if not re.match(r"\s*BRAND\s*:", l, re.I))
    up = text.upper()
    code = ""
    m = _CODE_RE.search(up)
    if m:
        code = m.group(1).strip("-./")
    body = _CODE_RE.sub(" ", up)
    f = {
        "watt": {_num(x) + "W" for x in _WATT_RE.findall(body)}
                | {_num(x) + "W/M" for x in _WATT_PER_M_RE.findall(body)},
        "cct": {x + "K" for x in _CCT_RE.findall(body) if 1700 <= int(x) <= 10000}
               | {re.sub(r"\s+", " ", x.upper()) for x in _LIGHT_COLOR_RE.findall(body)},
        "beam": {x + "°" for x in _BEAM_RE.findall(body) if 1 <= int(x) <= 360},
        "ip": {"IP" + x for x in _IP_RE.findall(body)},
        "size": set(),
        "dim": {name for name, rx in _DIMMING if rx.search(body)},
        "color": {("GREY" if c.upper() == "GRAY" else c.upper()) for c in _COLOR_RE.findall(body)},
    }
    for a, b, c in _SIZE_RE.findall(body):
        f["size"].add("×".join(_num(x) for x in (a, b, c) if x))
    for d in _DIA_RE.findall(body):
        f["size"].add("Ø" + _num(d))
    # Name words: what is left once the specs are taken out.
    rest = body
    for rx in (_WATT_PER_M_RE, _WATT_RE, _CCT_RE, _BEAM_RE, _IP_RE, _SIZE_RE, _DIA_RE, _LIGHT_COLOR_RE):
        rest = rx.sub(" ", rest)
    words = set()
    for w in _WORD_RE.findall(rest):
        w = w.strip("-").upper()
        if len(w) >= 3 and w not in _STOP and not w.isdigit():
            words.add(w)
    f["words"] = words
    f["code"] = code
    f["code_prefix"] = code.split("-")[0] if code else ""
    f["code_parts"] = set(p for p in code.split("-") if p) if code else set()
    f["first_line"] = text.split("\n")[0].strip()
    return f


SPEC_LABELS = [("watt", "Wattage", 15), ("cct", "CCT", 10), ("size", "Size", 10),
               ("beam", "Beam", 8), ("dim", "Dimming", 7), ("color", "Finish", 5), ("ip", "IP", 5)]
IDENTITY_WEIGHT = 40


def _identity(a, b):
    """0..1: is it the same product? Code prefix (the model code) is the
    strongest signal; otherwise how many name words they share."""
    if a["code_prefix"] and b["code_prefix"]:
        if a["code_prefix"] == b["code_prefix"]:
            return 1.0
    wa, wb = a["words"], b["words"]
    # a model code on one side typed as a word on the other ("SLAQU")
    if (a["code_prefix"] and a["code_prefix"] in wb) or (b["code_prefix"] and b["code_prefix"] in wa):
        return 1.0
    if not wa or not wb:
        return 0.0
    inter = len(wa & wb)
    if not inter:
        return 0.0
    return min(1.0, inter / min(len(wa), len(wb))) * (0.75 + 0.25 * inter / len(wa | wb))


def compare(now, then):
    """Score 0..100 plus the details that differ."""
    if now["code"] and then["code"] and now["code"] == then["code"]:
        return 100, [], [l for k, l, _w in SPEC_LABELS if now[k] or then[k]], 1.0
    ident = _identity(now, then)
    total_w = IDENTITY_WEIGHT
    got = IDENTITY_WEIGHT * ident
    diffs, same = [], []
    for key, label, w in SPEC_LABELS:
        a, b = now[key], then[key]
        if not a and not b:
            continue
        total_w += w
        if a and b:
            if a == b:
                got += w
                same.append(label)
            elif a & b:
                got += w * 0.6
                diffs.append({"label": label, "now": ", ".join(sorted(a)), "then": ", ".join(sorted(b))})
            else:
                diffs.append({"label": label, "now": ", ".join(sorted(a)), "then": ", ".join(sorted(b))})
        elif b:
            # a detail only one side states: unknown, not a conflict
            got += w * 0.7
            diffs.append({"label": label, "now": "", "then": ", ".join(sorted(b))})
        else:
            got += w * 0.7
            diffs.append({"label": label, "now": ", ".join(sorted(a)), "then": ""})
    score = round(100 * got / total_w) if total_w else 0
    return score, diffs, same, ident


# ---------------------------------------------------------------- companies
_CO_STOP = {"LLC", "L.L.C", "L.L.C.", "LTD", "CO", "CO.", "COMPANY", "TRADING", "TRD", "EST",
            "EST.", "ESTABLISHMENT", "FZE", "FZCO", "FZ", "FZC", "FZ-LLC", "DMCC", "GROUP",
            "THE", "AND", "&", "QTN", "QTNS", "QUOTATION", "QUOTATIONS", "INV", "INVOICE",
            "INVOICES", "DO", "PO", "LPO", "DELIVERY", "NOTE", "ORDER", "SPC", "WLL", "PJSC"}


def company_core(name):
    s = plain_text(name).upper().replace("_", " ").replace(",", " ")
    toks = [t.strip(".-") for t in re.split(r"\s+", s) if t.strip(".-")]
    core = [t for t in toks if t not in _CO_STOP]
    return core or toks


def same_company(a, b):
    ca, cb = company_core(a), company_core(b)
    if not ca or not cb:
        return False
    if ca == cb:
        return True
    short, long_ = (ca, cb) if len(ca) <= len(cb) else (cb, ca)
    # "LTS" vs "LTS TRADING LLC" / "LTS QTN": the shorter name opens the longer one
    return long_[:len(short)] == short


# ---------------------------------------------------------------- price
def parse_price(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v) if v > 0 else None
    s = re.sub(r"[^\d.\-]", "", str(v).replace(",", ""))
    try:
        f = float(s)
    except ValueError:
        return None
    return f if f > 0 else None


# ---------------------------------------------------------------- item cache
_ITEM_CACHE = {}   # path -> (mtime, [ {description, price, unit, qty} ])
_LOCK = threading.Lock()


def cached_items(path, reader):
    """Items of one document, read once per file version. Photos are
    dropped: only the text and price matter here."""
    try:
        mtime = os.path.getmtime(path)
        side = os.path.splitext(path)[0] + ".json"
        if os.path.isfile(side):
            mtime = max(mtime, os.path.getmtime(side))
    except OSError:
        return []
    with _LOCK:
        hit = _ITEM_CACHE.get(path)
    if hit and hit[0] == mtime:
        return hit[1]
    try:
        raw = reader(path) or []
    except Exception:
        raw = []
    out = []
    for it in raw:
        if not isinstance(it, dict):
            continue
        price = parse_price(it.get("price"))
        desc = it.get("description") or ""
        if price is None or not plain_text(desc):
            continue
        out.append({"description": desc, "price": price,
                    "unit": str(it.get("unit") or ""), "qty": it.get("qty") or ""})
    with _LOCK:
        _ITEM_CACHE[path] = (mtime, out)
    return out


def rank(description, past_items, limit=3, min_score=35):
    """past_items: dicts with description/price/doc info. Returns the closest
    ones (one per distinct description+price, newest kept), best first."""
    now = features(description)
    if not (now["words"] or now["code"] or now["watt"]):
        return []
    best = {}
    for p in past_items:
        then = p.get("_f") or features(p["description"])
        score, diffs, same, ident = compare(now, then)
        if score < min_score or ident <= 0:
            continue
        key = (plain_text(p["description"]).upper(), round(p["price"], 2))
        cur = best.get(key)
        if cur is None or (p.get("date") or "") > (cur.get("date") or ""):
            best[key] = {**{k: v for k, v in p.items() if k != "_f"},
                         "score": score, "diffs": diffs, "same": same}
    out = sorted(best.values(), key=lambda r: (r["score"], r.get("date") or ""), reverse=True)
    return out[:limit]
