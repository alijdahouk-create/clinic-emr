"""Shares the finished Clinic EMR with the other TMs: a view-only copy on the TMs share.

This PC builds everything (it reads the extracts on the TMs share, WeCare and Al Borg). When the data has changed -
new extracts read in, WeCare re-read - a consistent snapshot of the database (SQLite's own backup, never a
half-written file) is written to '<publish_dir>\\data' at most once per 'publish_every_minutes'. The other TMs open
'Clinic EMR Viewer.exe' from the same folder: it takes the newest snapshot and shows it read-only (viewer.py).

Files on the share: data\\emr.db (+ manifest.json, patients.json, Parameter dictionary.xlsx, wecare\\ documents that
were opened on this PC). A new snapshot is written under a temporary name and swapped in at the end.
"""
import json, os, shutil, sqlite3, threading, time

import emr_core as E

STATE = {"phase": "idle", "last": None, "error": None, "version": None}
_lock = threading.Lock()


def settings():
    s = E.load_settings()
    return s.get("publish_dir"), bool(s.get("publish", True)), int(s.get("publish_every_minutes", 60))


def _copy(src, dst):
    """Copy to the share under a temporary name, then swap it in (a viewer copying the old one keeps a whole file)."""
    tmp = dst + ".part"
    shutil.copyfile(src, tmp)
    for attempt in range(10):  # the old file may be held open for a moment by a viewer copying it
        try:
            os.replace(tmp, dst)
            return
        except PermissionError:
            time.sleep(6)
    raise PermissionError(f"could not replace {dst} - a viewer is still copying it; next time")


def sync_docs():
    """Copy WeCare documents downloaded on this PC that the share does not have yet (only new files)."""
    target, on, _ = settings()
    if not target or not on:
        return 0
    wec, n = os.path.join(E.DATA_DIR, "wecare"), 0
    for root, _, files in os.walk(wec):
        for fn in files:
            s = os.path.join(root, fn)
            d = os.path.join(target, "data", "wecare", os.path.relpath(s, wec))
            if not os.path.isfile(d) or os.path.getsize(d) != os.path.getsize(s):
                os.makedirs(os.path.dirname(d), exist_ok=True)
                shutil.copyfile(s, d)
                n += 1
    return n


def publish(version=None):
    """Snapshot the database and put it on the share. Returns the manifest."""
    target, on, _ = settings()
    if not target or not on:
        return None
    with _lock:
        STATE.update(phase="making a snapshot", error=None)
        work = os.path.join(E.DATA_DIR, "publish")
        os.makedirs(work, exist_ok=True)
        snap = os.path.join(work, "emr.db")
        try:
            if os.path.exists(snap):
                os.remove(snap)
            src = sqlite3.connect(os.path.join(E.DATA_DIR, "emr.db"), timeout=60)
            dst = sqlite3.connect(snap)
            src.backup(dst, pages=50000)  # consistent copy while the scanner keeps working
            dst.execute("PRAGMA journal_mode=DELETE")  # one plain file: no -wal / -shm needed by the viewers
            dst.commit()
            dst.close()
            src.close()
            STATE["phase"] = "copying to the TMs share"
            data = os.path.join(target, "data")
            os.makedirs(data, exist_ok=True)
            _copy(snap, os.path.join(data, "emr.db"))
            plist = os.path.join(E.DATA_DIR, "patients.json")
            if os.path.isfile(plist):
                _copy(plist, os.path.join(data, "patients.json"))
            # the screens themselves: the viewer shows this copy, so screen changes reach the TMs without a rebuild
            _copy(os.path.join(os.path.dirname(os.path.abspath(__file__)), "emr.html"), os.path.join(data, "emr.html"))
            try:  # the parameter dictionary of the KPI flow sheet
                dic = E.dictionary_path()
                if os.path.isfile(dic):
                    _copy(dic, os.path.join(data, "Parameter dictionary.xlsx"))
            except Exception:
                pass
            wec = os.path.join(E.DATA_DIR, "wecare")  # WeCare documents already downloaded here (only new ones copied)
            for root, _, files in os.walk(wec):
                for fn in files:
                    s = os.path.join(root, fn)
                    d = os.path.join(data, "wecare", os.path.relpath(s, wec))
                    if not os.path.isfile(d) or os.path.getsize(d) != os.path.getsize(s):
                        os.makedirs(os.path.dirname(d), exist_ok=True)
                        shutil.copyfile(s, d)
            man = {"published": time.strftime("%Y-%m-%d %H:%M:%S"), "stamp": time.time(), "version": version,
                   "size": os.path.getsize(snap), "by": os.environ.get("USERNAME", "")}
            with open(os.path.join(data, "manifest.json.part"), "w", encoding="utf-8") as f:
                json.dump(man, f)
            os.replace(os.path.join(data, "manifest.json.part"), os.path.join(data, "manifest.json"))
            os.remove(snap)
            STATE.update(phase="idle", last=man["published"], version=version)
            return man
        except Exception as e:
            STATE.update(phase="publish failed", error=f"{type(e).__name__}: {e}"[:300])
            raise


def auto_loop(scanner):
    """In the EMR service: publish when the data changed since the last snapshot, at most every N minutes."""
    time.sleep(300)  # let the first scan pass settle
    last_v, last_t = None, 0.0
    try:  # the last publish (also by an earlier run of the service) counts: no second copy right after one
        target = settings()[0]
        with open(os.path.join(target, "data", "manifest.json"), encoding="utf-8") as f:
            last_t = float(json.load(f).get("stamp") or 0)
        last_v = scanner.version  # nothing new read since that copy, as far as this run knows
    except Exception:
        pass
    while True:
        try:
            _, on, every = settings()
            if on and scanner.version != last_v and time.time() - last_t >= every * 60 \
                    and scanner.state.get("phase") in ("idle", "looking for new files", None):
                v = scanner.version
                publish(v)
                last_v, last_t = v, time.time()
        except Exception:
            pass
        time.sleep(300)
