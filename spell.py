"""Offline spell check for every text box in the app (Edy, 2026-12-19).

The word list is pyspellchecker's English frequency dictionary
(static/spell/en.json.gz, MIT, see LICENSE-pyspellchecker.txt), plus the
lighting/trade words below, plus British spellings derived from American
ones, plus this PC's own "Add to dictionary" words (spell_dictionary.json
next to the app). The front end sends only the words it hasn't asked about
yet; a word is reported only when it is unknown AND has a close suggestion,
so names, codes and brand words that look like nothing else stay quiet.
"""
import gzip
import json
import os
import threading

import engine

_DICT_PATH = os.path.join(engine.BASE, "static", "spell", "en.json.gz")
_CUSTOM_PATH = os.path.join(engine.DATA_BASE, "spell_dictionary.json")
_LETTERS = "abcdefghijklmnopqrstuvwxyz"

# Trade words the general dictionary lacks or ranks too low. Given a high
# frequency so they win as suggestions ("dimable" -> "dimmable").
TRADE_WORDS = """
dimmable non-dimmable luminaire luminaires downlight downlights uplight uplights
spotlight spotlights tracklight tracklights wallwasher wallwashers floodlight floodlights
lumen lumens lux cct cri ugr dali triac led leds smd cob pcb pmma ral rgb rgbw rgbww
tunable kelvin wattage wattages efficacy recessed trimless trimmed gimbal gimballed
bollard bollards inground in-ground diffuser diffusers opal microprismatic prismatic
louvre louvres louver louvers honeycomb baffle baffles reflector reflectors anodised
anodized powder-coated powdercoated extrusion extrusions polycarbonate aluminium
aluminum dimmer dimmers dimming driver drivers drivers' downlighter emergency
accessories accessory luminance illuminance photometric photometry ip ik ac dc
linear pendant pendants surface-mounted semi-recessed adjustable rotatable tiltable
lightings electricals electrical fittings fitting commissioning warranty
lpo qtn aed trn llc fze fzco fz est qty pcs nos mtr mtrs sqm
dubai sharjah ajman fujairah abu dhabi khaimah quwain umm ras al ain quoz jebel ali
deira barsha jumeirah karama bur emirates emirati uae
sololuce artemis watt ads
colour colours coloured grey greys centre centres metre metres litre litres catalogue
catalogues programme programmes licence licences favour behaviour labour neighbour
lm lm/w lux kelvin candela candelas cd lumen-maintenance lifespan lifetime
luminous illuminance luminance photometric photometry goniophotometer ies ldt eulumdat
cri ra r9 tm-30 sdcm macadam binning bin ugr lor dlor ulor efficacy wattage
cct ccts tunable tunable-white dim-to-warm warm-white cool-white daylight neutral-white
chromaticity colorimetry spectral spd blue-light flicker flicker-free stroboscopic svm pst
ip20 ip44 ip54 ip65 ip66 ip67 ip68 ik07 ik08 ik09 ik10 ingress
led leds smd cob csp pcb mcpcb heatsink heat-sink heatsinks thermal
driver drivers constant-current constant-voltage cc cv psu transformer transformers
ballast ballasts dimmer dimmers dimming dimmable non-dimmable dali dali-2 dmx dmx512
rdm triac phase-cut leading-edge trailing-edge casambi zigbee bluetooth knx 0-10v 1-10v
emergency em self-test maintained non-maintained inverter
luminaire luminaires downlight downlights downlighter uplight uplights uplighter
spotlight spotlights tracklight tracklights floodlight floodlights wallwasher wallwashers
wallwash wall-washer grazer grazers inground in-ground bollard bollards pendant pendants
highbay high-bay lowbay low-bay streetlight streetlights linear profile profiles
strip strips neon flex led-strip cove coves batten battens troffer troffers panel panels
recessed surface-mounted semi-recessed trimless trimmed trim gimbal gimballed
adjustable rotatable tiltable swivel anti-glare antiglare glare snoot snoots
diffuser diffusers opal frosted microprismatic prismatic lens lenses optic optics
reflector reflectors louvre louvres louver louvers honeycomb baffle baffles cowl cowls
cutout cut-out spigot spigots canopy canopies end-cap endcap endcaps
anodised anodized powder-coated powdercoated die-cast diecast extruded extrusion
extrusions polycarbonate pmma acrylic aluminium aluminum stainless galvanised galvanized
ral matt satin brushed chrome champagne
beam beams narrow medium wide flood spot asymmetric symmetric elliptical batwing
ugr<19 cutoff cut-off rgb rgbw rgbww rgbcct pixel addressable
""".split()

_lock = threading.Lock()
_words = None        # word -> frequency
_custom = None       # set of lower-case words added on this PC
_cache = {}          # (lower-case word, near_only) -> suggestions ([] = fine)


def _load():
    global _words
    if _words is not None:
        return _words
    with _lock:
        if _words is None:
            try:
                with gzip.open(_DICT_PATH, "rt", encoding="utf-8") as f:
                    d = json.load(f)
            except Exception:
                d = {}
            top = max(d.values()) if d else 1
            for w in TRADE_WORDS:
                d[w] = max(d.get(w, 0), top // 1000)
            _words = d
    return _words


def custom_words():
    global _custom
    if _custom is None:
        try:
            with open(_CUSTOM_PATH, encoding="utf-8") as f:
                _custom = {str(w).lower() for w in json.load(f)}
        except Exception:
            _custom = set()
    return _custom


def _save_custom():
    tmp = _CUSTOM_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(sorted(_custom), f, ensure_ascii=False, indent=0)
    os.replace(tmp, _CUSTOM_PATH)


def add_word(word):
    w = (word or "").strip().lower()
    if not w:
        return
    custom_words().add(w)
    _save_custom()
    _cache.clear()


def remove_word(word):
    w = (word or "").strip().lower()
    if w in custom_words():
        _custom.discard(w)
        _save_custom()
    _cache.clear()


def _british_ok(w, words):
    """colourful/organise/centre style spellings count when the American
    form is a known word."""
    swaps = (("isation", "ization"), ("ise", "ize"), ("ised", "ized"), ("ising", "izing"),
             ("our", "or"), ("tre", "ter"), ("ogue", "og"), ("lled", "led"),
             ("lling", "ling"), ("ller", "ler"), ("yse", "yze"), ("ence", "ense"))
    for a, b in swaps:
        i = w.find(a)
        while i != -1:
            if w[:i] + b + w[i + len(a):] in words:
                return True
            i = w.find(a, i + 1)
    return False


def known(w):
    words = _load()
    if w in words or w in custom_words():
        return True
    if w.endswith(("'s", "’s")) and known(w[:-2]):
        return True
    if w.endswith("s") and w[:-1] in custom_words():
        return True
    return _british_ok(w, words)


def _edits1(w):
    splits = [(w[:i], w[i:]) for i in range(len(w) + 1)]
    out = set()
    for a, b in splits:
        if b:
            out.add(a + b[1:])
            for c in _LETTERS:
                out.add(a + c + b[1:])
        if len(b) > 1:
            out.add(a + b[1] + b[0] + b[2:])
        for c in _LETTERS:
            out.add(a + c + b)
    return out


def _suggest(w, near_only=False):
    words = _load()
    e1 = _edits1(w)
    cands = {c for c in e1 if c in words}
    if not cands and not near_only and len(w) <= 16:
        cands = {c2 for c1 in e1 for c2 in _edits1(c1) if c2 in words}
    cands.discard(w)
    return sorted(cands, key=lambda c: -words.get(c, 0))[:3]


def _match_case(src, sug):
    if src.isupper():
        return sug.upper()
    if src[:1].isupper():
        return sug[:1].upper() + sug[1:]
    return sug


def check_words(raw_words):
    """{word: [suggestions]} for the words that look misspelled."""
    out = {}
    for raw in raw_words[:400]:
        if not isinstance(raw, str):
            continue
        w = raw.strip()
        lw = w.lower()
        if len(lw) < 3 or len(lw) > 30 or not lw.replace("'", "").replace("’", "").isalpha():
            continue
        # Capitalised and ALL-CAPS words are often names (Rashid, Palermo)
        # or product names: only a one-letter slip counts for those.
        near = w[:1].isupper()
        key = (lw, near)
        if key not in _cache:
            _cache[key] = [] if known(lw) else _suggest(lw, near)
        sugs = _cache[key]
        if sugs:
            out[raw] = [_match_case(w, s) for s in sugs]
    return out
