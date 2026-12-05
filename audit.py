r"""
Audit log for Admin Tools (Edy, 2026-12-05): who created, edited, deleted,
moved, downloaded or printed which document, every user/permission change,
logins and failed logins, backups and restores.

---- How it's stored ----
- Each PC keeps one JSON array per UTC day of ITS OWN events and uploads it
  to R2 as "system/audit/<YYYY-MM-DD>/<pc>.json". Like activity.py, a PC
  only ever writes its own objects, so PCs never overwrite each other.
- Events are also kept on disk (DATA_BASE/_audit/<day>.json) so nothing is
  lost while offline; a background loop pushes changed days every 30s.
- The admin view reads the last N days from every PC and merges them.
  Objects older than KEEP_DAYS are deleted when an admin opens the view.
"""
import datetime
import json
import os
import threading
from concurrent.futures import ThreadPoolExecutor

import engine
import photo_store
from activity import pc_name

PREFIX = "system/audit/"
KEEP_DAYS = 400
LOCAL_DIR = os.path.join(engine.DATA_BASE, "_audit")
PUSH_SECONDS = 30

_LOCK = threading.Lock()
_DAYS = {}        # day -> list of events (this PC), loaded lazily
_DIRTY = set()    # days not yet in R2
_WAKE = threading.Event()
_READ_CACHE = {}  # key -> (etag, events)

# Human labels, also used by the admin filter.
ACTIONS = {
    "login": "Logged in", "login_failed": "Failed login", "logout": "Logged out",
    "doc_created": "Created document", "doc_edited": "Edited document",
    "doc_deleted": "Deleted document", "doc_cloned": "Copied document",
    "doc_moved": "Moved document", "doc_downloaded": "Downloaded document",
    "doc_printed": "Printed document", "exp_status": "Expense status",
    "invoice_paid": "Invoice paid/unpaid", "trash_restored": "Restored from bin",
    "trash_purged": "Deleted forever", "user_saved": "User added/changed",
    "user_deleted": "User removed", "user_suspended": "User suspended",
    "user_unsuspended": "User unsuspended", "user_signed_out": "User signed out everywhere",
    "password_changed": "Changed own password",
    "password_reset_requested": "Asked for a password reset", "password_reset_decided": "Decided a password reset",
    "password_reset_done": "Reset password (forgot password)", "settings_changed": "Settings changed",
    "backup_made": "Backup made", "backup_restored": "Backup restored",
    "approval_requested": "Approval requested", "approval_decided": "Approval decided",
    "numbering_changed": "Numbering changed",
}


def _now():
    return datetime.datetime.now(datetime.timezone.utc)


def _local_path(day):
    return os.path.join(LOCAL_DIR, day + "_" + _safe_pc() + ".json")


def _safe_pc():
    return "".join(c if c.isalnum() or c in "-_" else "_" for c in pc_name())


def _load_day(day):
    if day not in _DAYS:
        try:
            with open(_local_path(day), encoding="utf-8") as f:
                _DAYS[day] = json.load(f)
        except (OSError, ValueError):
            _DAYS[day] = []
    return _DAYS[day]


def log(action, user=None, **details):
    """Record one event. Never raises: an audit failure must never break
    the action itself."""
    try:
        now = _now()
        day = now.strftime("%Y-%m-%d")
        ev = {"at": now.strftime("%Y-%m-%dT%H:%M:%SZ"), "action": action, "user": user or "",
              "pc": pc_name()}
        for k, v in details.items():
            if v not in (None, "", [], {}):
                ev[k] = v
        with _LOCK:
            events = _load_day(day)
            events.append(ev)
            os.makedirs(LOCAL_DIR, exist_ok=True)
            tmp = _local_path(day) + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(events, f, ensure_ascii=False)
            os.replace(tmp, _local_path(day))
            _DIRTY.add(day)
        _WAKE.set()
    except Exception:
        pass


def _push(day):
    with _LOCK:
        body = json.dumps(_load_day(day), ensure_ascii=False).encode("utf-8")
    photo_store.put_bytes(PREFIX + day + "/" + _safe_pc() + ".json", body, "application/json",
                          allow_bundled_write=True)


def _loop():
    # Days written while offline (or before a restart) are pushed too.
    try:
        for name in os.listdir(LOCAL_DIR):
            if name.endswith("_" + _safe_pc() + ".json"):
                _DIRTY.add(name[:10])
    except OSError:
        pass
    while True:
        _WAKE.wait(PUSH_SECONDS)
        _WAKE.clear()
        if not photo_store.is_configured():
            continue
        with _LOCK:
            days = list(_DIRTY)
            _DIRTY.clear()
        for day in days:
            try:
                _push(day)
            except Exception:
                with _LOCK:
                    _DIRTY.add(day)


threading.Thread(target=_loop, daemon=True, name="audit-push").start()


def _list_objects(prefix):
    client = photo_store._client()
    bucket = photo_store._bucket()
    out, token = [], None
    while True:
        kwargs = {"Bucket": bucket, "Prefix": prefix}
        if token:
            kwargs["ContinuationToken"] = token
        resp = client.list_objects_v2(**kwargs)
        out.extend(resp.get("Contents", []))
        if not resp.get("IsTruncated"):
            return out
        token = resp.get("NextContinuationToken")


def _read(obj):
    key, etag = obj["Key"], obj.get("ETag")
    hit = _READ_CACHE.get(key)
    if hit and hit[0] == etag:
        return hit[1]
    data, _ct = photo_store.get_bytes(key)
    events = json.loads(data.decode("utf-8"))
    _READ_CACHE[key] = (etag, events)
    return events


def _safe_read(o):
    try:
        return _read(o)
    except Exception:
        return []


def list_events(days=30):
    """Every event from every PC in the last `days` days, newest first.
    Without a cloud connection, only this PC's own events."""
    since = (_now() - datetime.timedelta(days=days)).strftime("%Y-%m-%d")
    events = []
    if photo_store.is_configured():
        objs = _list_objects(PREFIX)
        cutoff = (_now() - datetime.timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d")
        for o in objs:
            if o["Key"][len(PREFIX):len(PREFIX) + 10] < cutoff:
                try:
                    photo_store.delete_key(o["Key"], allow_bundled_write=True)
                except Exception:
                    pass
        objs = [o for o in objs if o["Key"][len(PREFIX):len(PREFIX) + 10] >= since]
        with ThreadPoolExecutor(max_workers=8) as ex:
            for evs in ex.map(_safe_read, objs):
                events.extend(evs)
        # This PC's newest events may not be pushed yet: take local ones
        # for its own key instead of the R2 copy.
        mine = "_" + _safe_pc() + ".json"
        events = [e for e in events if e.get("pc") != pc_name()]
    else:
        mine = None
    try:
        for name in os.listdir(LOCAL_DIR):
            if name.endswith("_" + _safe_pc() + ".json") and name[:10] >= since:
                with _LOCK:
                    events.extend(list(_load_day(name[:10])))
    except OSError:
        pass
    events.sort(key=lambda e: e.get("at") or "", reverse=True)
    return events
