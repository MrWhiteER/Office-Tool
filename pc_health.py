r"""
PC health for Admin Tools (Edy, 2026-12-05): every PC running the app
writes a small status object to R2 every few minutes,
"system/pcs/<pc>.json": app version, who's logged in there, last document
sync, cloud connection, uploads still waiting, last backup and free disk.
The admin view lists every PC and flags ones on an old version or that
haven't checked in for a while.
"""
import datetime
import json
import os
import shutil
import threading
import time

import engine
import photo_store
from activity import pc_name
from version import APP_VERSION

PREFIX = "system/pcs/"
EVERY_SECONDS = 300
STALE_HOURS = 24

_EXTRA = {"fn": None}


def _now():
    return datetime.datetime.now(datetime.timezone.utc)


def _safe_pc():
    return "".join(c if c.isalnum() or c in "-_" else "_" for c in pc_name())


def snapshot():
    rec = {"pc": pc_name(), "app_version": APP_VERSION, "windows_user": os.environ.get("USERNAME") or "",
           "updated_at": _now().strftime("%Y-%m-%dT%H:%M:%SZ")}
    try:
        du = shutil.disk_usage(engine.DATA_BASE)
        rec["disk_free_gb"] = round(du.free / 1024 ** 3, 1)
        rec["disk_total_gb"] = round(du.total / 1024 ** 3, 1)
    except OSError:
        pass
    if _EXTRA["fn"]:
        try:
            rec.update(_EXTRA["fn"]() or {})
        except Exception:
            pass
    return rec


def push():
    if not photo_store.is_configured():
        return
    photo_store.put_bytes(PREFIX + _safe_pc() + ".json", json.dumps(snapshot()).encode("utf-8"),
                          "application/json", allow_bundled_write=True)


def _loop():
    time.sleep(20)
    while True:
        try:
            push()
        except Exception:
            pass
        time.sleep(EVERY_SECONDS)


def start(extra_fn):
    _EXTRA["fn"] = extra_fn
    threading.Thread(target=_loop, daemon=True, name="pc-health").start()


def _vkey(v):
    try:
        return tuple(int(x) for x in str(v).split("."))
    except ValueError:
        return (0,)


def list_pcs():
    if not photo_store.is_configured():
        return [dict(snapshot(), seen_minutes_ago=0, issues=[])]
    client = photo_store._client()
    resp = client.list_objects_v2(Bucket=photo_store._bucket(), Prefix=PREFIX)
    out = []
    for o in resp.get("Contents", []):
        try:
            data, _ct = photo_store.get_bytes(o["Key"])
            rec = json.loads(data.decode("utf-8"))
        except Exception:
            continue
        mod = o.get("LastModified")
        rec["seen_minutes_ago"] = int((_now() - mod).total_seconds() // 60) if mod else None
        out.append(rec)
    if not any(r.get("pc") == pc_name() for r in out):
        out.append(dict(snapshot(), seen_minutes_ago=0))
    newest = max((_vkey(r.get("app_version")) for r in out), default=(0,))
    for r in out:
        issues = []
        if _vkey(r.get("app_version")) < newest:
            issues.append("Old version")
        if r.get("seen_minutes_ago") is not None and r["seen_minutes_ago"] > STALE_HOURS * 60:
            issues.append("Not seen for over a day")
        if r.get("cloud_ok") is False:
            issues.append("Can't reach the cloud")
        if (r.get("pending_uploads") or 0) > 0:
            issues.append(f"{r['pending_uploads']} upload(s) waiting")
        if r.get("disk_free_gb") is not None and r["disk_free_gb"] < 5:
            issues.append("Low disk space")
        r["issues"] = issues
    out.sort(key=lambda r: (r.get("seen_minutes_ago") is None, r.get("seen_minutes_ago") or 0))
    return out
