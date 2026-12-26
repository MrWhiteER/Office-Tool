"""Where drafts are kept on this PC (2026-12-26).

Until now every draft of a brand lived in ONE file, drafts/<BRAND>.json, with
the photos inside it, and the whole file was written again every 5 seconds.
With 80 datasheet drafts at 6 MB of photos each that is 500 MB per save, and
one bad write would take all of them. Now:

  drafts/<BRAND>/<id>.json                 one draft, text only
  drafts/<BRAND>/history/<id>/<time>.json  older copies of that draft
  drafts/<BRAND>/state.json                see _import_legacy()
  drafts/photos/<sha1>.txt                 each photo once, never rewritten

A photo in a draft is stored as "draftphoto:<sha1>". The name is the photo's
own fingerprint, so a damaged photo is noticed when it is read. A draft that
can't be read is replaced by its newest good older copy, and only that draft.
"""
import datetime
import hashlib
import json
import os
import re
import shutil
import threading
import time
import uuid

import engine

ROOT = os.path.join(engine.DATA_BASE, "drafts")
PHOTOS = os.path.join(ROOT, "photos")
REF = "draftphoto:"
PHOTO_MIN_CHARS = 4096
HISTORY_KEEP = 10
HISTORY_EVERY_SECS = 10 * 60
KEEP_UNUSED_SECS = 30 * 24 * 3600   # photos and older copies no draft needs any more

LOCK = threading.RLock()
DIRTY = threading.Event()   # something changed: the cloud copy loop has work

_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,80}$")
_REF_RE = re.compile(r"draftphoto:([0-9a-f]{40})")
_fetch_photo = None   # set by app.py: sha1 -> the photo's cloud copy, or None


def valid_id(did):
    return bool(_ID_RE.match(did or ""))


def new_id():
    return f"d_{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}"


def _dir(brand):
    return os.path.join(ROOT, brand.upper())


def _path(brand, did):
    if not valid_id(did):
        raise ValueError("Bad draft id.")
    return os.path.join(_dir(brand), did + ".json")


def _history_dir(brand, did):
    return os.path.join(_dir(brand), "history", did)


def _write(path, text):
    """The old file stays whole until the new one is safely on the disk.
    Windows refuses the swap while something else (antivirus, a backup) has
    the file open for a moment, so it is tried again for about 2 seconds."""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = f"{path}.{os.getpid()}.{uuid.uuid4().hex}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
            f.flush()
            os.fsync(f.fileno())
        for attempt in range(8):
            try:
                os.replace(tmp, path)
                return
            except PermissionError:
                if attempt == 7:
                    raise
                time.sleep(0.05 * (attempt + 1))
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def _read(path):
    """The draft in this file, or None when it is missing or damaged."""
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
    except FileNotFoundError:
        return None
    except (ValueError, UnicodeDecodeError):
        return None
    return d if isinstance(d, dict) and d.get("id") and isinstance(d.get("data"), dict) else None


# ------------------------------------------------------------------ photos

def _photo_path(sha):
    return os.path.join(PHOTOS, sha + ".txt")


def _store_photo(uri):
    sha = hashlib.sha1(uri.encode("utf-8")).hexdigest()
    path = _photo_path(sha)
    if os.path.exists(path) and os.path.getsize(path) == len(uri.encode("utf-8")):
        os.utime(path, None)   # in use again: the 30 days start over
    else:
        _write(path, uri)
    return sha


def read_photo(sha):
    """The photo as it was saved, or None. A damaged or missing file is
    fetched back from its cloud copy when there is one."""
    good = lambda t: t is not None and hashlib.sha1(t.encode("utf-8")).hexdigest() == sha
    try:
        with open(_photo_path(sha), encoding="utf-8", newline="") as f:
            text = f.read()
    except (OSError, UnicodeDecodeError):
        text = None
    if good(text):
        return text
    try:
        text = _fetch_photo(sha) if _fetch_photo else None
    except Exception:
        text = None
    if good(text):
        _write(_photo_path(sha), text)
        return text
    return None


def _swap(value, fn):
    if isinstance(value, str):
        return fn(value)
    if isinstance(value, dict):
        return {k: _swap(v, fn) for k, v in value.items()}
    if isinstance(value, list):
        return [_swap(v, fn) for v in value]
    return value


def _take_photos_out(data):
    return _swap(data, lambda s: REF + _store_photo(s) if len(s) >= PHOTO_MIN_CHARS and s.startswith("data:") else s)


def with_photos(draft, missing=None):
    """A copy of the draft with the real photos in it again. Photos that are
    really gone are left empty and counted in `missing` (a list)."""
    def put(s):
        if not s.startswith(REF):
            return s
        uri = read_photo(s[len(REF):])
        if uri is None:
            if missing is not None:
                missing.append(s[len(REF):])
            return ""
        return uri
    return dict(draft, data=_swap(draft.get("data") or {}, put))


def _photo_count(draft):
    return len(_REF_RE.findall(json.dumps(draft.get("data") or {})))


# ------------------------------------------------------------------ older copies

def _stamps(brand, did):
    try:
        return sorted(n[:-5] for n in os.listdir(_history_dir(brand, did)) if n.endswith(".json"))
    except OSError:
        return []


def _keep_old_copy(brand, old, new):
    """Before `old` is overwritten: keep a copy of it every 10 minutes, and
    always when the new one has fewer photos or another name."""
    did = old["id"]
    have = _stamps(brand, did)
    if have and new is not None and _photo_count(new) >= _photo_count(old) and new.get("company") == old.get("company"):
        try:
            last = datetime.datetime.strptime(have[-1][:15], "%Y%m%d-%H%M%S")
            if 0 <= (datetime.datetime.now() - last).total_seconds() < HISTORY_EVERY_SECS:
                return
        except ValueError:
            pass
    name = datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    _write(os.path.join(_history_dir(brand, did), name + ".json"), json.dumps(old))
    for stamp in have[:max(0, len(have) + 1 - HISTORY_KEEP)]:
        try:
            os.remove(os.path.join(_history_dir(brand, did), stamp + ".json"))
        except OSError:
            pass


def history(brand, did):
    """Older copies, newest first: [{stamp, updated, company, photos}]."""
    out = []
    with LOCK:
        if not valid_id(did):
            return out
        for stamp in reversed(_stamps(brand, did)):
            d = _read(os.path.join(_history_dir(brand, did), stamp + ".json"))
            if d:
                out.append({"stamp": stamp, "updated": d.get("updated") or "", "company": d.get("company") or "",
                            "photos": _photo_count(d)})
    return out


def restore(brand, did, stamp):
    """Puts an older copy back. The copy it replaces is kept as well."""
    with LOCK:
        if stamp not in _stamps(brand, did):
            return None
        old = _read(os.path.join(_history_dir(brand, did), stamp + ".json"))
        if not old:
            return None
        now = _read(_path(brand, did))
        if now:
            _keep_old_copy(brand, now, None)
        old["updated"] = datetime.datetime.now().isoformat(timespec="seconds")
        _write(_path(brand, did), json.dumps(old))
        DIRTY.set()
        return old


# ------------------------------------------------------------------ drafts

def read(brand, did):
    """One draft (photos as references), or None."""
    with LOCK:
        _import_legacy(brand)
        return _read_or_repair(brand, did) if valid_id(did) else None


def _read_or_repair(brand, did):
    path = _path(brand, did)
    d = _read(path)
    if d or not os.path.exists(path):
        return d
    for stamp in reversed(_stamps(brand, did)):
        d = _read(os.path.join(_history_dir(brand, did), stamp + ".json"))
        if d:
            shutil.copyfile(path, path + ".damaged")
            _write(path, json.dumps(d))
            print(f"[drafts] {brand}/{did} could not be read; put back the copy of {stamp}")
            return d
    print(f"[drafts] {brand}/{did} could not be read and has no older copy; left as it is")
    return None


def load(brand):
    """Every draft of the brand (photos as references)."""
    with LOCK:
        _import_legacy(brand)
        try:
            names = sorted(os.listdir(_dir(brand)))
        except OSError:
            return []
        ids = [n[:-5] for n in names if n.endswith(".json") and n != "state.json" and valid_id(n[:-5])]
        return [d for d in (_read_or_repair(brand, i) for i in ids) if d]


def write(brand, draft):
    """Saves one draft; no other draft is touched. Returns it with its photos
    as references."""
    with LOCK:
        _import_legacy(brand)
        return _write_draft(brand, draft)


def _write_draft(brand, draft):
    path = _path(brand, draft["id"])
    draft = dict(draft, data=_take_photos_out(draft.get("data") or {}))
    old = _read(path)
    if old:
        _keep_old_copy(brand, old, draft)
    _write(path, json.dumps(draft))
    DIRTY.set()
    return draft


def delete(brand, did):
    """Its older copies stay for 30 days (see tidy)."""
    with LOCK:
        state = _state(brand)
        state["gone"][did] = datetime.datetime.now().isoformat(timespec="seconds")
        _save_state(brand, state)
        try:
            os.remove(_path(brand, did))
        except FileNotFoundError:
            pass
        DIRTY.set()


# ------------------------------------------------------------------ the old single file

def _state(brand):
    try:
        with open(os.path.join(_dir(brand), "state.json"), encoding="utf-8") as f:
            s = json.load(f)
        return {"legacy": s.get("legacy"), "gone": dict(s.get("gone") or {})}
    except (OSError, ValueError, AttributeError, TypeError):
        return {"legacy": None, "gone": {}}


def _save_state(brand, state):
    _write(os.path.join(_dir(brand), "state.json"), json.dumps(state))


def _import_legacy(brand):
    """Takes over drafts/<BRAND>.json. That file is only read, never changed
    or removed, so an older version of the app opened on the same PC still
    finds its drafts. If that version saves something, the file is different
    and the newer drafts in it come over too. `gone` keeps drafts that were
    deleted or generated here from coming back."""
    path = os.path.join(ROOT, brand.upper() + ".json")
    try:
        st = os.stat(path)
    except OSError:
        return
    sig = [st.st_mtime_ns, st.st_size]
    state = _state(brand)
    if state["legacy"] == sig:
        return
    drafts = None
    for p in (path, path + ".bak"):
        try:
            with open(p, encoding="utf-8") as f:
                got = json.load(f)
            if isinstance(got, list):
                drafts = got
                break
        except (OSError, ValueError):
            print(f"[drafts] {p} could not be read")
    for d in drafts or []:
        if not isinstance(d, dict) or not valid_id(d.get("id")) or not isinstance(d.get("data"), dict):
            continue
        updated = str(d.get("updated") or "")
        if state["gone"].get(d["id"], "") >= updated and d["id"] in state["gone"]:
            continue
        have = _read(_path(brand, d["id"]))
        if have and str(have.get("updated") or "") >= updated:
            continue
        _write_draft(brand, d)
    state["legacy"] = sig
    _save_state(brand, state)


# ------------------------------------------------------------------ tidy

def brands():
    try:
        return [n for n in os.listdir(ROOT) if n != "photos" and os.path.isdir(os.path.join(ROOT, n))]
    except OSError:
        return []


def tidy(now=None):
    """Drops older copies of drafts that are gone, and photos nothing uses,
    once they are 30 days old."""
    now = now or time.time()
    with LOCK:
        used = set()
        for b in brands():
            hist = os.path.join(_dir(b), "history")
            for did in (os.listdir(hist) if os.path.isdir(hist) else []):
                folder = os.path.join(hist, did)
                if not os.path.exists(os.path.join(_dir(b), did + ".json")) and \
                        now - os.path.getmtime(folder) > KEEP_UNUSED_SECS:
                    shutil.rmtree(folder, ignore_errors=True)
            for root, _dirs, files in os.walk(_dir(b)):
                for fn in files:
                    with open(os.path.join(root, fn), encoding="utf-8", errors="replace") as f:
                        used.update(_REF_RE.findall(f.read()))
        for fn in (os.listdir(PHOTOS) if os.path.isdir(PHOTOS) else []):
            p = os.path.join(PHOTOS, fn)
            if fn.split(".")[0] not in used and now - os.path.getmtime(p) > KEEP_UNUSED_SECS:
                os.remove(p)


# ------------------------------------------------------------------ cloud copy

def cloud_files():
    """{name: signature} of what the cloud copy should hold: the drafts and
    the photos they use, not the older copies."""
    out = {}
    with LOCK:
        for b in brands():
            for d in load(b):
                p = _path(b, d["id"])
                out[f"{b}/{d['id']}.json"] = str(os.stat(p).st_mtime_ns)
                for sha in _REF_RE.findall(json.dumps(d["data"])):
                    if os.path.exists(_photo_path(sha)):
                        out[f"photos/{sha}.txt"] = sha
    return out


def cloud_read(name):
    with LOCK:
        with open(os.path.join(ROOT, *name.split("/")), "rb") as f:
            return f.read()
