r"""
Automatic daily backups for Admin Tools (Edy, 2026-12-05).

What a backup holds (one zip):
- cloud/...   every small shared JSON in R2 under system/ (accounts, clients,
              trash list, approvals, numbering, role templates, ...), except
              the bulky or self-managing parts (activity, audit, backups,
              profile pictures, pc health).
- local/...   this PC's own data files: config.json, finance/ (Statement of
              Account ledger), submissions/, drafts/, clients/ (legacy).
- documents_manifest.json   every document in R2 (key, size, date), so a
              lost file can at least be identified.

Where: "system/backups/<YYYY-MM-DD>/<pc>.zip" in R2 (KEEP_DAYS kept) and
DATA_BASE/_backups/<day>.zip on the PC (LOCAL_KEEP kept), so a backup exists
even offline. Each PC backs itself up once a day (its ledger/submissions
are its own); the cloud part is the same on every PC.

Restore: pick a backup and which parts. A fresh "before-restore" backup is
always taken first, so a restore can itself be undone.
"""
import datetime
import io
import json
import os
import threading
import time
import zipfile

import engine
import photo_store
from activity import pc_name

PREFIX = "system/backups/"
KEEP_DAYS = 30
LOCAL_DIR = os.path.join(engine.DATA_BASE, "_backups")
LOCAL_KEEP = 14
CLOUD_SKIP = ("system/activity/", "system/audit/", "system/backups/", "system/profile_pictures/",
              "system/pcs/", "system/drafts_backup/")
LOCAL_PARTS = ("config.json", "finance", "submissions", "drafts", "clients")

_LOCK = threading.Lock()
STATUS = {"last_backup": None, "last_error": None, "running": False}


def _now():
    return datetime.datetime.now(datetime.timezone.utc)


def _safe_pc():
    return "".join(c if c.isalnum() or c in "-_" else "_" for c in pc_name())


def _list(prefix):
    client = photo_store._client()
    bucket = photo_store._bucket()
    out, token = [], None
    while True:
        kw = {"Bucket": bucket, "Prefix": prefix}
        if token:
            kw["ContinuationToken"] = token
        resp = client.list_objects_v2(**kw)
        out.extend(resp.get("Contents", []))
        if not resp.get("IsTruncated"):
            return out
        token = resp.get("NextContinuationToken")


def build_zip(reason="daily"):
    """Returns (zip bytes, summary dict)."""
    buf = io.BytesIO()
    summary = {"made_at": _now().strftime("%Y-%m-%dT%H:%M:%SZ"), "pc": pc_name(), "reason": reason,
               "cloud_files": 0, "local_files": 0, "documents": 0}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        if photo_store.is_configured():
            for o in _list(photo_store.SYSTEM_PREFIX):
                key = o["Key"]
                if key.startswith(CLOUD_SKIP) or o.get("Size", 0) > 20 * 1024 * 1024:
                    continue
                try:
                    data, _ct = photo_store.get_bytes(key)
                except Exception:
                    continue
                z.writestr("cloud/" + key, data)
                summary["cloud_files"] += 1
            try:
                docs = [{"key": o["Key"], "size": o.get("Size"),
                         "modified": o["LastModified"].strftime("%Y-%m-%dT%H:%M:%SZ") if o.get("LastModified") else None}
                        for o in _list(photo_store.DOCUMENTS_PREFIX)]
                z.writestr("documents_manifest.json", json.dumps(docs, indent=1))
                summary["documents"] = len(docs)
            except Exception:
                pass
        for part in LOCAL_PARTS:
            src = os.path.join(engine.DATA_BASE, part)
            if os.path.isfile(src):
                z.write(src, "local/" + part)
                summary["local_files"] += 1
            elif os.path.isdir(src):
                for root, _dirs, files in os.walk(src):
                    for fn in files:
                        if fn.endswith(".tmp"):
                            continue
                        full = os.path.join(root, fn)
                        if os.path.getsize(full) > 50 * 1024 * 1024:
                            continue
                        arc = "local/" + os.path.relpath(full, engine.DATA_BASE).replace(os.sep, "/")
                        z.write(full, arc)
                        summary["local_files"] += 1
        z.writestr("backup_info.json", json.dumps(summary, indent=1))
    return buf.getvalue(), summary


def make_backup(reason="daily"):
    """Builds a backup, keeps a local copy, uploads it. Returns summary."""
    with _LOCK:
        STATUS["running"] = True
        try:
            data, summary = build_zip(reason)
            day = _now().strftime("%Y-%m-%d")
            stamp = _now().strftime("%H%M%S")
            name = day if reason == "daily" else f"{day}_{stamp}_{reason}"
            os.makedirs(LOCAL_DIR, exist_ok=True)
            with open(os.path.join(LOCAL_DIR, name + ".zip"), "wb") as f:
                f.write(data)
            locals_ = sorted(n for n in os.listdir(LOCAL_DIR) if n.endswith(".zip"))
            for n in locals_[:-LOCAL_KEEP]:
                try:
                    os.remove(os.path.join(LOCAL_DIR, n))
                except OSError:
                    pass
            summary["size"] = len(data)
            if photo_store.is_configured():
                key = PREFIX + day + "/" + _safe_pc() + ("" if reason == "daily" else f"_{stamp}_{reason}") + ".zip"
                photo_store.put_bytes(key, data, "application/zip", allow_bundled_write=True)
                summary["key"] = key
                _prune()
            STATUS["last_backup"] = summary
            STATUS["last_error"] = None
            return summary
        except Exception as e:
            STATUS["last_error"] = str(e)
            raise
        finally:
            STATUS["running"] = False


def _prune():
    cutoff = (_now() - datetime.timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d")
    for o in _list(PREFIX):
        if o["Key"][len(PREFIX):len(PREFIX) + 10] < cutoff:
            try:
                photo_store.delete_key(o["Key"], allow_bundled_write=True)
            except Exception:
                pass


def _reason_of(suffix):
    # "" -> daily, "_103352_manual" -> manual
    parts = suffix.strip("_").split("_")
    return parts[-1] if len(parts) >= 2 else "daily"


def list_backups():
    """Every backup in R2 (all PCs) plus this PC's local ones that never
    reached the cloud, newest first."""
    out, cloud_mine = [], set()
    if photo_store.is_configured():
        me = _safe_pc()
        for o in _list(PREFIX):
            k = o["Key"]
            rest = k[len(PREFIX):]
            day, name = rest[:10], rest[11:].rsplit(".", 1)[0]
            suffix = name[len(me):] if name == me or name.startswith(me + "_") else None
            if suffix is not None:
                cloud_mine.add(day + suffix)
            out.append({"id": "cloud:" + k, "where": "cloud", "day": day,
                        "pc": name if suffix is None else pc_name(),
                        "reason": _reason_of(suffix or ""), "size": o.get("Size"),
                        "made_at": o["LastModified"].strftime("%Y-%m-%dT%H:%M:%SZ") if o.get("LastModified") else day})
    try:
        for n in os.listdir(LOCAL_DIR):
            if not n.endswith(".zip"):
                continue
            stem = n[:-4]
            if stem in cloud_mine:
                continue
            p = os.path.join(LOCAL_DIR, n)
            out.append({"id": "local:" + n, "where": "local", "day": n[:10], "pc": pc_name(),
                        "reason": _reason_of(stem[10:]), "size": os.path.getsize(p),
                        "made_at": datetime.datetime.fromtimestamp(os.path.getmtime(p), datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")})
    except OSError:
        pass
    out.sort(key=lambda b: b["made_at"], reverse=True)
    for b in out:
        b["label"] = b["made_at"]
    return out


def read_backup(bid):
    if bid.startswith("cloud:"):
        key = bid[6:]
        if not key.startswith(PREFIX):
            raise ValueError("Not a backup.")
        data, _ct = photo_store.get_bytes(key)
        return data
    if bid.startswith("local:"):
        name = os.path.basename(bid[6:])
        with open(os.path.join(LOCAL_DIR, name), "rb") as f:
            return f.read()
    raise ValueError("Unknown backup.")


def restore(bid, parts):
    """parts: subset of {"cloud", "local"}. Takes a before-restore backup
    first. Returns counts."""
    data = read_backup(bid)
    make_backup("before-restore")
    counts = {"cloud": 0, "local": 0}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in z.namelist():
            if name.startswith("cloud/") and "cloud" in parts and photo_store.is_configured():
                key = name[len("cloud/"):]
                if not key.startswith(photo_store.SYSTEM_PREFIX) or key.startswith(CLOUD_SKIP):
                    continue
                photo_store.put_bytes(key, z.read(name), "application/json", allow_bundled_write=True)
                counts["cloud"] += 1
            elif name.startswith("local/") and "local" in parts:
                rel = name[len("local/"):]
                if ".." in rel.split("/") or not rel.split("/")[0] in LOCAL_PARTS:
                    continue
                dest = os.path.join(engine.DATA_BASE, *rel.split("/"))
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                tmp = dest + ".tmp"
                with open(tmp, "wb") as f:
                    f.write(z.read(name))
                os.replace(tmp, dest)
                counts["local"] += 1
    return counts


def _has_today():
    day = _now().strftime("%Y-%m-%d")
    return os.path.exists(os.path.join(LOCAL_DIR, day + ".zip"))


def _loop():
    time.sleep(90)  # let startup sync finish first
    while True:
        try:
            if not _has_today():
                make_backup("daily")
        except Exception:
            pass
        time.sleep(3600)


def start_daily():
    threading.Thread(target=_loop, daemon=True, name="daily-backup").start()
